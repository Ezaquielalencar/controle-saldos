-- =====================================================================
-- Controle de Solicitações de Saldo  ·  estrutura do banco (Supabase)
-- Cole tudo no Supabase em: SQL Editor > New query > Run
-- Pode rodar de novo sem perder dados (cria só o que falta).
-- =====================================================================

-- 1. Perfis: um por usuário (operador ou supervisor) ---------------------
create table if not exists public.perfis (
  id        uuid primary key references auth.users(id) on delete cascade,
  usuario   text not null unique,
  nome      text not null,
  papel     text not null default 'operador' check (papel in ('operador','supervisor')),
  ativo     boolean not null default true,
  criado_em timestamptz not null default now()
);

-- Quando o supervisor cria um usuário no painel do Supabase, o perfil nasce sozinho.
-- O usuário é a parte do e-mail antes do @ (ex.: joao@saldos.app -> joao).
create or replace function public.criar_perfil() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  insert into public.perfis (id, usuario, nome)
  values (new.id, lower(split_part(new.email,'@',1)), upper(split_part(new.email,'@',1)))
  on conflict (id) do nothing;
  return new;
end $$;
drop trigger if exists ao_criar_usuario on auth.users;
create trigger ao_criar_usuario after insert on auth.users
  for each row execute function public.criar_perfil();

-- Quem está logado é supervisor (e ativo)?
create or replace function public.eh_supervisor() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from public.perfis where id = auth.uid() and papel = 'supervisor' and ativo);
$$;
-- Filial de quem está logado (vazio = supervisor GERAL, vê todas as filiais).
alter table public.perfis add column if not exists filial text;
create or replace function public.minha_filial() returns text
language sql stable security definer set search_path = public as $$
  select filial from public.perfis where id = auth.uid();
$$;
create or replace function public.eh_geral() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from public.perfis where id = auth.uid() and papel = 'supervisor' and ativo and coalesce(filial,'') = '');
$$;
-- Supervisor enxerga a filial f? (geral: todas; de filial: só a dele)
create or replace function public.ve_filial(f text) returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from public.perfis where id = auth.uid() and papel = 'supervisor' and ativo
                 and (coalesce(filial,'') = '' or filial = f));
$$;

-- Só o supervisor GERAL muda papel e filial de alguém (ninguém se promove sozinho).
create or replace function public.proteger_perfil() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  -- pelo painel do Supabase (sem login do site) pode tudo; no site, só o geral muda,
  -- e nunca a própria filial/papel (para não perder o acesso geral sem querer)
  if auth.uid() is not null and (not public.eh_geral() or new.id = auth.uid()) then
    new.papel := old.papel; new.filial := old.filial;
  end if;
  new.filial := nullif(upper(trim(new.filial)), '');
  return new;
end $$;
drop trigger if exists proteger_perfil on public.perfis;
create trigger proteger_perfil before update on public.perfis
  for each row execute function public.proteger_perfil();

create or replace function public.eh_ativo() returns boolean
language sql stable security definer set search_path = public as $$
  select exists (select 1 from public.perfis where id = auth.uid() and ativo);
$$;

-- 2. Solicitações ---------------------------------------------------------
create table if not exists public.solicitacoes (
  id               uuid primary key default gen_random_uuid(),
  operador_id      uuid references public.perfis(id),   -- vazio = sem operador
  nome             text not null,
  cpf              text not null,
  convenio         text,
  produto          text,
  banco            text,
  data_solicitacao date not null default current_date,
  status           text not null default 'Solicitado'
                   check (status in ('Solicitado','Recebido','Inserido','Pago','Recusado','Cancelado')),
  data_retorno     date,
  valor            numeric(14,2),
  protocolo        text,
  obs              text,
  criado_em        timestamptz not null default now(),
  atualizado_em    timestamptz not null default now(),
  atualizado_por   uuid
);
-- Saldos separados por produto (vêm do retorno do banco):
--   mf = M FÁCIL · bn = BENEFÍCIO (Credcesta) · ou = outros cartões
--   _hoje = saldo na data do retorno · _futuro = saldo no vencimento à frente (data_projecao)
alter table public.solicitacoes add column if not exists mf_hoje         numeric(14,2);
alter table public.solicitacoes add column if not exists mf_futuro       numeric(14,2);
alter table public.solicitacoes add column if not exists bn_hoje         numeric(14,2);
alter table public.solicitacoes add column if not exists bn_futuro       numeric(14,2);
alter table public.solicitacoes add column if not exists ou_hoje         numeric(14,2);
alter table public.solicitacoes add column if not exists ou_futuro       numeric(14,2);
alter table public.solicitacoes add column if not exists data_projecao   date;
alter table public.solicitacoes add column if not exists retorno_arquivo text;
alter table public.solicitacoes add column if not exists contratos       jsonb;
alter table public.solicitacoes add column if not exists filial          text;   -- nomenclatura da filial / unidade
create index if not exists solicitacoes_operador on public.solicitacoes(operador_id);
create index if not exists solicitacoes_data on public.solicitacoes(data_solicitacao);

-- Operador não mexe em status, saldo, retorno nem troca o dono da solicitação.
create or replace function public.proteger_campos() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if not public.eh_supervisor() then
    if tg_op = 'INSERT' then
      new.operador_id := auth.uid();
      new.status := 'Solicitado'; new.valor := null; new.data_retorno := null;
      new.mf_hoje := null; new.mf_futuro := null; new.bn_hoje := null; new.bn_futuro := null;
      new.ou_hoje := null; new.ou_futuro := null; new.data_projecao := null;
      new.retorno_arquivo := null; new.contratos := null;
    else
      new.operador_id := old.operador_id; new.status := old.status;
      new.valor := old.valor; new.data_retorno := old.data_retorno;
      new.criado_em := old.criado_em;
      new.mf_hoje := old.mf_hoje; new.mf_futuro := old.mf_futuro; new.bn_hoje := old.bn_hoje; new.bn_futuro := old.bn_futuro;
      new.ou_hoje := old.ou_hoje; new.ou_futuro := old.ou_futuro; new.data_projecao := old.data_projecao;
      new.retorno_arquivo := old.retorno_arquivo; new.contratos := old.contratos;
    end if;
  end if;
  -- quem não é geral só grava na própria filial
  if not public.eh_geral() then
    new.filial := public.minha_filial();
  end if;
  new.filial := nullif(upper(trim(new.filial)), '');
  new.atualizado_em := now();
  new.atualizado_por := auth.uid();
  return new;
end $$;
drop trigger if exists proteger on public.solicitacoes;
create trigger proteger before insert or update on public.solicitacoes
  for each row execute function public.proteger_campos();

-- 3. Histórico: toda mudança fica registrada e não pode ser apagada ---------
create table if not exists public.historico (
  id              bigint generated always as identity primary key,
  solicitacao_id  uuid not null,
  operador_id     uuid,
  quando          timestamptz not null default now(),
  quem            uuid,
  acao            text not null,
  status          text,
  valor           numeric(14,2),
  detalhe         text
);
alter table public.historico add column if not exists filial text;
create index if not exists historico_sol on public.historico(solicitacao_id);

create or replace function public.registrar_historico() returns trigger
language plpgsql security definer set search_path = public as $$
declare d text := '';
begin
  if tg_op = 'INSERT' then
    insert into public.historico(solicitacao_id, operador_id, quem, acao, status, valor, filial)
    values (new.id, new.operador_id, auth.uid(), 'Criada', new.status, new.valor, new.filial);
  elsif tg_op = 'UPDATE' then
    if new.status is distinct from old.status then d := d || 'Status: ' || old.status || ' → ' || new.status || '. '; end if;
    if new.valor is distinct from old.valor then d := d || 'Saldo: ' || coalesce(old.valor::text,'—') || ' → ' || coalesce(new.valor::text,'—') || '. '; end if;
    if new.operador_id is distinct from old.operador_id then d := d || 'Operador alterado. '; end if;
    if new.filial is distinct from old.filial then d := d || 'Filial: ' || coalesce(old.filial,'—') || ' → ' || coalesce(new.filial,'—') || '. '; end if;
    if new.obs is distinct from old.obs then d := d || 'Observação alterada. '; end if;
    if new.retorno_arquivo is distinct from old.retorno_arquivo and new.retorno_arquivo is not null then d := d || 'Retorno importado: ' || new.retorno_arquivo || '. '; end if;
    if d = '' then d := 'Dados do cliente alterados.'; end if;
    insert into public.historico(solicitacao_id, operador_id, quem, acao, status, valor, detalhe, filial)
    values (new.id, new.operador_id, auth.uid(), 'Atualizada', new.status, new.valor, trim(d), new.filial);
  else
    insert into public.historico(solicitacao_id, operador_id, quem, acao, status, valor, detalhe, filial)
    values (old.id, old.operador_id, auth.uid(), 'Excluída', old.status, old.valor, old.nome || ' · ' || old.cpf, old.filial);
  end if;
  return null;
end $$;
drop trigger if exists historico_trg on public.solicitacoes;
create trigger historico_trg after insert or update or delete on public.solicitacoes
  for each row execute function public.registrar_historico();

-- 4. Regras de acesso (RLS) ------------------------------------------------
alter table public.perfis       enable row level security;
alter table public.solicitacoes enable row level security;
alter table public.historico    enable row level security;

drop policy if exists perfis_ler on public.perfis;
create policy perfis_ler on public.perfis for select to authenticated
  using (id = auth.uid() or public.eh_geral() or (public.eh_supervisor() and filial = public.minha_filial()));
drop policy if exists perfis_editar on public.perfis;
create policy perfis_editar on public.perfis for update to authenticated
  using (public.eh_geral() or (public.eh_supervisor() and filial = public.minha_filial()))
  with check (public.eh_geral() or (public.eh_supervisor() and filial = public.minha_filial()));

drop policy if exists sol_ler on public.solicitacoes;
create policy sol_ler on public.solicitacoes for select to authenticated
  using (public.ve_filial(filial) or (operador_id = auth.uid() and public.eh_ativo()));
drop policy if exists sol_criar on public.solicitacoes;
create policy sol_criar on public.solicitacoes for insert to authenticated
  with check (public.ve_filial(filial) or (operador_id = auth.uid() and public.eh_ativo()));
drop policy if exists sol_editar on public.solicitacoes;
create policy sol_editar on public.solicitacoes for update to authenticated
  using (public.ve_filial(filial) or (operador_id = auth.uid() and public.eh_ativo()))
  with check (public.ve_filial(filial) or operador_id = auth.uid());
drop policy if exists sol_excluir on public.solicitacoes;
create policy sol_excluir on public.solicitacoes for delete to authenticated
  using (public.ve_filial(filial));

drop policy if exists hist_ler on public.historico;
create policy hist_ler on public.historico for select to authenticated
  using (public.ve_filial(filial) or (operador_id = auth.uid() and public.eh_ativo()));
-- Ninguém grava ou apaga histórico direto: só o gatilho acima.

-- Permissões de tabela (as regras acima decidem quais linhas cada um vê).
grant usage on schema public to authenticated;
grant select, insert, update, delete on public.solicitacoes to authenticated;
grant select, update on public.perfis to authenticated;
grant select on public.historico to authenticated;
grant execute on function public.eh_supervisor(), public.eh_ativo(), public.eh_geral(), public.minha_filial(), public.ve_filial(text) to authenticated;

-- Ninguém sem login acessa nada.
revoke all on public.perfis, public.solicitacoes, public.historico from anon;
revoke insert, update, delete on public.historico from authenticated;
revoke insert, delete on public.perfis from authenticated;
revoke execute on function public.eh_supervisor(), public.eh_ativo(), public.eh_geral(), public.minha_filial(), public.ve_filial(text) from anon;

-- 5. Atualização ao vivo ---------------------------------------------------
do $$ begin
  alter publication supabase_realtime add table public.solicitacoes;
exception when others then null; end $$;

-- 6. Criar operador e redefinir senha pelo site (só supervisor) -------------
create extension if not exists pgcrypto with schema extensions;

-- Libera o ajuste de papel/filial quando é o próprio criar_usuario que está gravando.
create or replace function public.proteger_perfil() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if coalesce(current_setting('app.criando_usuario', true), '') <> '1'
     and auth.uid() is not null and (not public.eh_geral() or new.id = auth.uid()) then
    new.papel := old.papel; new.filial := old.filial;
  end if;
  new.filial := nullif(upper(trim(new.filial)), '');
  return new;
end $$;

create or replace function public.criar_usuario(p_email text, p_nome text, p_senha text, p_papel text default 'operador', p_filial text default null)
returns uuid
language plpgsql security definer set search_path = public, extensions, auth as $$
declare uid uuid := gen_random_uuid(); u text; f text; pp text;
begin
  if not public.eh_supervisor() then raise exception 'Só o supervisor cria usuários.'; end if;
  p_email := lower(trim(p_email)); u := split_part(p_email, '@', 1);
  if u !~ '^[a-z0-9._-]{2,40}$' then raise exception 'Usuário inválido: use letras, números, ponto ou traço (sem espaço).'; end if;
  if length(coalesce(p_senha,'')) < 6 then raise exception 'A senha precisa ter pelo menos 6 caracteres.'; end if;
  if exists (select 1 from auth.users where lower(email) = p_email) then raise exception 'Esse usuário já existe.'; end if;
  if public.eh_geral() then
    pp := case when p_papel = 'supervisor' then 'supervisor' else 'operador' end;
    f := nullif(upper(trim(p_filial)), '');
  else  -- supervisor de filial: só cria operador da própria filial
    pp := 'operador'; f := public.minha_filial();
  end if;

  insert into auth.users (instance_id, id, aud, role, email, encrypted_password, email_confirmed_at,
    raw_app_meta_data, raw_user_meta_data, created_at, updated_at,
    confirmation_token, recovery_token, email_change_token_new, email_change)
  values ('00000000-0000-0000-0000-000000000000', uid, 'authenticated', 'authenticated', p_email,
    crypt(p_senha, gen_salt('bf')), now(),
    '{"provider":"email","providers":["email"]}', '{}', now(), now(), '', '', '', '');
  insert into auth.identities (id, user_id, provider_id, identity_data, provider, last_sign_in_at, created_at, updated_at)
  values (gen_random_uuid(), uid, uid::text, jsonb_build_object('sub', uid::text, 'email', p_email, 'email_verified', true),
    'email', now(), now(), now());

  perform set_config('app.criando_usuario', '1', true);
  update public.perfis set nome = coalesce(nullif(upper(trim(p_nome)), ''), upper(u)), papel = pp, filial = f where id = uid;
  perform set_config('app.criando_usuario', '', true);
  return uid;
end $$;

create or replace function public.redefinir_senha(p_id uuid, p_senha text)
returns void
language plpgsql security definer set search_path = public, extensions, auth as $$
declare alvo public.perfis;
begin
  if not public.eh_supervisor() then raise exception 'Só o supervisor redefine senha.'; end if;
  if length(coalesce(p_senha,'')) < 6 then raise exception 'A senha precisa ter pelo menos 6 caracteres.'; end if;
  select * into alvo from public.perfis where id = p_id;
  if not found then raise exception 'Usuário não encontrado.'; end if;
  if alvo.cargo = 'CEO' and p_id <> auth.uid() then raise exception 'A senha do CEO só pode ser trocada por ele mesmo.'; end if;
  -- supervisor de filial só redefine operador da própria filial
  if not public.eh_geral() and (alvo.papel <> 'operador' or alvo.filial is distinct from public.minha_filial()) then
    raise exception 'Você só pode redefinir a senha de operadores da sua filial.';
  end if;
  update auth.users set encrypted_password = crypt(p_senha, gen_salt('bf')), updated_at = now() where id = p_id;
end $$;

revoke execute on function public.criar_usuario(text,text,text,text,text), public.redefinir_senha(uuid,text) from public, anon;
grant execute on function public.criar_usuario(text,text,text,text,text), public.redefinir_senha(uuid,text) to authenticated;

notify pgrst, 'reload schema';

-- 7. Cargo (ex.: CEO) e exclusão de usuário pelo site -----------------------
alter table public.perfis add column if not exists cargo text;  -- rótulo exibido (ex.: CEO); vazio = papel normal

-- CEO é intocável pelo site: ninguém muda papel, filial, acesso ou cargo dele.
create or replace function public.proteger_perfil() returns trigger
language plpgsql security definer set search_path = public as $$
begin
  if auth.uid() is not null then
    if old.cargo = 'CEO' and new.id <> auth.uid() then
      new.papel := old.papel; new.filial := old.filial; new.ativo := old.ativo;
    end if;
    if new.cargo is distinct from old.cargo then new.cargo := old.cargo; end if;
    if coalesce(current_setting('app.criando_usuario', true), '') <> '1'
       and (not public.eh_geral() or new.id = auth.uid()) then
      new.papel := old.papel; new.filial := old.filial;
    end if;
  end if;
  new.filial := nullif(upper(trim(new.filial)), '');
  return new;
end $$;

create or replace function public.excluir_usuario(p_id uuid)
returns void
language plpgsql security definer set search_path = public, auth as $$
declare alvo public.perfis;
begin
  if not public.eh_supervisor() then raise exception 'Só o supervisor exclui usuários.'; end if;
  if p_id = auth.uid() then raise exception 'Você não pode excluir o seu próprio usuário.'; end if;
  select * into alvo from public.perfis where id = p_id;
  if not found then raise exception 'Usuário não encontrado.'; end if;
  if alvo.cargo = 'CEO' then raise exception 'O usuário do CEO não pode ser excluído.'; end if;
  if not public.eh_geral() and (alvo.papel <> 'operador' or alvo.filial is distinct from public.minha_filial()) then
    raise exception 'Você só pode excluir operadores da sua filial.';
  end if;
  -- as solicitações do operador ficam, sem operador, com o nome dele anotado
  update public.solicitacoes
     set operador_id = null,
         obs = concat_ws(' · ', nullif(obs, ''), 'Operador excluído: ' || alvo.nome)
   where operador_id = p_id;
  delete from auth.users where id = p_id;   -- o perfil sai junto (on delete cascade)
end $$;
revoke execute on function public.excluir_usuario(uuid) from public, anon;
grant execute on function public.excluir_usuario(uuid) to authenticated;

update public.perfis set cargo = 'CEO', nome = 'ANDERSON LUIZ' where usuario = 'anderson.santos';

notify pgrst, 'reload schema';

-- Migração: status 'Inserido' (rodar uma vez em bancos já criados)
-- alter table public.solicitacoes drop constraint if exists solicitacoes_status_check;
-- alter table public.solicitacoes add constraint solicitacoes_status_check
--   check (status in ('Solicitado','Recebido','Inserido','Pago','Recusado','Cancelado'));
