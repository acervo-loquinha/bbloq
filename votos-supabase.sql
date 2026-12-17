-- =====================================================================
-- Biblioteca Loquinha: votos nas fics ("Mais queridinhas")
-- Cola tudo isto no Supabase: SQL Editor > New query > Run.
-- Pode ser executado mais de uma vez sem estragar nada.
-- =====================================================================

create table if not exists public.votos (
  fic_id     text        not null,
  voter      text        not null,           -- código aleatório guardado no navegador de cada pessoa
  ip_hash    text,                           -- impressão digital do IP (só para limitar abusos)
  created_at timestamptz not null default now(),
  primary key (fic_id, voter)
);

-- Ninguém lê nem escreve na tabela diretamente: só pelas funções abaixo.
alter table public.votos enable row level security;
revoke all on table public.votos from anon, authenticated;

-- Total de votos por fic (público)
create or replace function public.votos_por_fic()
returns table (fic_id text, total bigint)
language sql stable security definer set search_path = public
as $$ select v.fic_id, count(*)::bigint from public.votos v group by v.fic_id $$;

-- Fics em que este navegador já votou
create or replace function public.meus_votos(p_voter text)
returns table (fic_id text)
language sql stable security definer set search_path = public
as $$ select v.fic_id from public.votos v where v.voter = p_voter $$;

-- Votar (um voto por fic por navegador; limites contra abuso)
create or replace function public.votar(p_fic text, p_voter text)
returns void
language plpgsql security definer set search_path = public
as $$
declare
  v_ip     text := '';
  v_hash   text;
  v_recent int  := 0;
  v_total  int  := 0;
begin
  if p_fic is null or length(p_fic) = 0 or length(p_fic) > 120
     or p_voter is null or length(p_voter) < 16 or length(p_voter) > 80 then
    raise exception 'dados invalidos';
  end if;

  begin
    v_ip := split_part(coalesce((current_setting('request.headers', true)::json) ->> 'x-forwarded-for', ''), ',', 1);
  exception when others then
    v_ip := '';
  end;
  v_hash := case when v_ip <> '' then md5(v_ip) else null end;

  -- no máximo 300 votos por navegador
  select count(*) into v_total from public.votos where voter = p_voter;
  if v_total >= 300 then raise exception 'limite por pessoa atingido'; end if;

  -- no máximo 60 votos novos por IP em 24 horas
  if v_hash is not null then
    select count(*) into v_recent from public.votos
     where ip_hash = v_hash and created_at > now() - interval '24 hours';
    if v_recent >= 60 then raise exception 'limite diario atingido'; end if;
  end if;

  insert into public.votos (fic_id, voter, ip_hash)
  values (p_fic, p_voter, v_hash)
  on conflict (fic_id, voter) do nothing;
end
$$;

-- Tirar o voto (só quem votou, que é quem conhece o seu código)
create or replace function public.desvotar(p_fic text, p_voter text)
returns void
language sql security definer set search_path = public
as $$ delete from public.votos where fic_id = p_fic and voter = p_voter $$;

revoke all on function public.votos_por_fic() from public;
revoke all on function public.meus_votos(text) from public;
revoke all on function public.votar(text, text) from public;
revoke all on function public.desvotar(text, text) from public;
grant execute on function public.votos_por_fic()        to anon, authenticated;
grant execute on function public.meus_votos(text)       to anon, authenticated;
grant execute on function public.votar(text, text)      to anon, authenticated;
grant execute on function public.desvotar(text, text)   to anon, authenticated;
