-- AVISOS POR E-MAIL: quem acompanha uma fic recebe um e-mail quando sai capítulo novo.
-- Cola tudo no Supabase: SQL Editor -> New query -> Run. Pode correr mais de uma vez sem estragar nada.
--
-- Ninguém de fora consegue LER esta tabela (nem o site). O site só consegue chamar as 3 funções no fim:
--   assinar(...)   cadastra um e-mail numa fic
--   confirmar(...) confirma o e-mail (link enviado por e-mail)
--   cancelar(...)  cancela uma fic ou todos os avisos (link no fim de cada e-mail)
-- Quem lê os e-mails e envia os avisos é o teu script avisar_atualizacoes.py, com a chave secreta.

create table if not exists public.assinantes (
  id                  bigint generated always as identity primary key,
  email               text not null unique,                       -- sempre em minúsculas
  token               uuid not null unique default gen_random_uuid(),
  confirmado          boolean not null default false,
  confirmacao_enviada timestamptz,
  criado              timestamptz not null default now()
);

create table if not exists public.assinaturas (
  assinante_id bigint not null references public.assinantes(id) on delete cascade,
  fic_id       text   not null,
  ultimo_cap   int,                                                -- nº de capítulos já avisado
  criado       timestamptz not null default now(),
  primary key (assinante_id, fic_id)
);

alter table public.assinantes  enable row level security;
alter table public.assinaturas enable row level security;
revoke all on public.assinantes, public.assinaturas from anon, authenticated;
grant select, insert, update, delete on public.assinantes, public.assinaturas to service_role;

-- ---------------------------------------------------------------- assinar
create or replace function public.assinar(p jsonb)
returns void
language plpgsql
security definer
set search_path = public
as $$
declare
  v_email text := lower(trim(coalesce(p->>'email', '')));
  v_fic   text := trim(coalesce(p->>'fic_id', ''));
  v_caps  int  := nullif(p->>'caps', '')::int;
  v_id    bigint;
begin
  if coalesce((p->>'consentimento')::boolean, false) is not true then
    raise exception 'consentimento obrigatório';
  end if;
  if length(v_email) > 254 or v_email !~ '^[^@[:space:]]+@[^@[:space:]]+\.[^@[:space:]]+$' then
    raise exception 'e-mail inválido';
  end if;
  if length(v_fic) = 0 or length(v_fic) > 120 then
    raise exception 'fic inválida';
  end if;
  -- trava simples contra abuso: poucos cadastros novos (ainda sem confirmar) por hora
  if (select count(*) from public.assinantes
       where confirmado = false and criado > now() - interval '1 hour') > 300 then
    raise exception 'muitos pedidos agora, tente mais tarde';
  end if;

  insert into public.assinantes (email) values (v_email) on conflict (email) do nothing;
  select id into v_id from public.assinantes where email = v_email;

  if (select count(*) from public.assinaturas where assinante_id = v_id) >= 40 then
    raise exception 'limite de fics por e-mail';
  end if;
  insert into public.assinaturas (assinante_id, fic_id, ultimo_cap)
  values (v_id, v_fic, v_caps)
  on conflict (assinante_id, fic_id) do nothing;
end;
$$;

-- -------------------------------------------------------------- confirmar
create or replace function public.confirmar(p_token uuid)
returns boolean
language plpgsql
security definer
set search_path = public
as $$
declare n int;
begin
  update public.assinantes set confirmado = true where token = p_token;
  get diagnostics n = row_count;
  return n > 0;
end;
$$;

-- --------------------------------------------------------------- cancelar
-- p_fic vazio = cancela tudo (apaga o e-mail); com p_fic = cancela só essa fic.
create or replace function public.cancelar(p_token uuid, p_fic text default null)
returns boolean
language plpgsql
security definer
set search_path = public
as $$
declare v_id bigint;
begin
  select id into v_id from public.assinantes where token = p_token;
  if v_id is null then return false; end if;
  if p_fic is null or p_fic = '' then
    delete from public.assinantes where id = v_id;
  else
    delete from public.assinaturas where assinante_id = v_id and fic_id = p_fic;
  end if;
  return true;
end;
$$;

revoke all on function public.assinar(jsonb), public.confirmar(uuid), public.cancelar(uuid, text) from public;
grant execute on function public.assinar(jsonb), public.confirmar(uuid), public.cancelar(uuid, text) to anon, authenticated;
