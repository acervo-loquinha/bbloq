-- Votos "Mais queridinhas" (sem login). Cola tudo isto no Supabase: SQL Editor > New query > Run.
-- A tabela fica fechada (RLS ligado, sem políticas): o site só consegue usar as 3 funções no fim.

create table if not exists public.votos (
  fic_id  text not null check (fic_id ~ '^[A-Za-z0-9._-]{1,80}$'),
  voter   text not null check (length(voter) between 8 and 64),
  ip_hash text,
  criado  timestamptz not null default now(),
  primary key (fic_id, voter)
);
create index if not exists votos_ip_idx on public.votos (ip_hash, criado);
alter table public.votos enable row level security;

-- total de votos de cada fic
create or replace function public.contagens()
returns table(fic_id text, total bigint)
language sql security definer set search_path = public as $$
  select v.fic_id, count(*) from public.votos v group by v.fic_id
$$;

-- fics em que este visitante já votou
create or replace function public.meus_votos(p_voter text)
returns table(fic_id text)
language sql security definer set search_path = public as $$
  select v.fic_id from public.votos v where v.voter = p_voter
$$;

-- vota; se já tinha votado, tira o voto. Limite: 60 votos novos por hora por ligação (IP).
create or replace function public.alternar_voto(p_fic text, p_voter text)
returns json
language plpgsql security definer set search_path = public as $$
declare ip text := ''; h text; votou boolean; t bigint;
begin
  if p_fic !~ '^[A-Za-z0-9._-]{1,80}$' or length(p_voter) not between 8 and 64 then
    raise exception 'dados inválidos';
  end if;
  begin
    ip := split_part(coalesce((current_setting('request.headers', true))::json->>'x-forwarded-for', ''), ',', 1);
  exception when others then ip := '';
  end;
  h := md5(coalesce(ip, '') || 'loquinha');
  if exists (select 1 from public.votos where fic_id = p_fic and voter = p_voter) then
    delete from public.votos where fic_id = p_fic and voter = p_voter;
    votou := false;
  else
    if (select count(*) from public.votos where ip_hash = h and criado > now() - interval '1 hour') >= 60 then
      raise exception 'limite de votos por hora';
    end if;
    insert into public.votos (fic_id, voter, ip_hash) values (p_fic, p_voter, h);
    votou := true;
  end if;
  select count(*) into t from public.votos where fic_id = p_fic;
  return json_build_object('votou', votou, 'total', t);
end $$;

revoke all on function public.contagens(), public.meus_votos(text), public.alternar_voto(text, text) from public;
grant execute on function public.contagens(), public.meus_votos(text), public.alternar_voto(text, text) to anon;
