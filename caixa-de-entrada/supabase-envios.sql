-- CAIXA DE ENTRADA de fics enviadas pelo formulário do site.
-- Cola tudo no Supabase: SQL Editor > New query > Run.
-- A tabela fica FECHADA (RLS ligado, sem políticas, sem permissões para o público): quem visita o site só consegue
-- chamar a função enviar_fic(). Tu vês tudo no Table Editor (tabela "envios" ou vista "caixa_de_entrada").

create table if not exists public.envios (
  id       bigint generated always as identity primary key,
  criado   timestamptz not null default now(),
  estado   text not null default 'pendente' check (estado in ('pendente','importado','rejeitado')),
  titulo   text not null,
  apelido  text,
  autora   text not null,
  ship     text,
  classif  text,
  status   text,
  tags     text,
  sinopse  text not null,
  site     text,
  wattpad  text,
  ao3      text,
  capa     text,          -- imagem pequena em base64 (opcional)
  ip_hash  text,
  nota     text           -- espaço para as tuas notas
);
create index if not exists envios_estado_idx on public.envios (estado, criado);
create index if not exists envios_ip_idx on public.envios (ip_hash, criado);
alter table public.envios enable row level security;
revoke all on public.envios from anon, authenticated;

-- Vista só para ti (Table Editor): pendentes primeiro, sem a imagem pesada.
create or replace view public.caixa_de_entrada with (security_invoker = true) as
  select id, criado, estado, titulo, apelido, autora, ship, classif, status, sinopse, site, wattpad, ao3,
         (coalesce(capa,'') <> '') as tem_capa, nota
  from public.envios
  order by (estado = 'pendente') desc, criado desc;
revoke all on public.caixa_de_entrada from anon, authenticated;

-- Função chamada pelo site. Valida tudo no servidor e limita: 5 envios por hora e 20 por dia por ligação (IP).
create or replace function public.enviar_fic(p jsonb)
returns json
language plpgsql security definer set search_path = public as $$
declare
  v_titulo  text := left(btrim(coalesce(p->>'titulo','')), 120);
  v_autora  text := left(btrim(coalesce(p->>'autora','')), 80);
  v_sinopse text := left(btrim(coalesce(p->>'sinopse','')), 1200);
  v_apelido text := left(btrim(coalesce(p->>'apelido','')), 80);
  v_ship    text := left(btrim(coalesce(p->>'ship','')), 60);
  v_classif text := btrim(coalesce(p->>'classif',''));
  v_status  text := btrim(coalesce(p->>'status',''));
  v_tags    text := left(btrim(coalesce(p->>'tags','')), 200);
  v_site    text := left(btrim(coalesce(p->>'site','')), 500);
  v_wp      text := left(btrim(coalesce(p->>'wattpad','')), 500);
  v_ao3     text := left(btrim(coalesce(p->>'ao3','')), 500);
  v_capa    text := coalesce(p->>'capa','');
  ip text := ''; h text;
begin
  if v_titulo = '' or v_autora = '' or v_sinopse = '' then raise exception 'faltam campos'; end if;
  if v_site = '' and v_wp = '' and v_ao3 = '' then raise exception 'falta um link'; end if;
  if (v_site <> '' and v_site !~* '^https?://') or (v_wp <> '' and v_wp !~* '^https?://')
     or (v_ao3 <> '' and v_ao3 !~* '^https?://') then raise exception 'link inválido'; end if;
  if v_wp <> '' and v_wp !~* 'wattpad\.com' then raise exception 'link do Wattpad inválido'; end if;
  if v_ao3 <> '' and v_ao3 !~* 'archiveofourown\.org' then raise exception 'link do AO3 inválido'; end if;
  if v_classif not in ('Livre','+16','+18','Gatilho emocional') then v_classif := ''; end if;
  if v_status not in ('Concluída','Em andamento') then v_status := ''; end if;
  if v_capa <> '' and (length(v_capa) > 200000 or v_capa !~ '^data:image/jpeg;base64,[A-Za-z0-9+/=]+$') then v_capa := ''; end if;
  begin
    ip := split_part(coalesce((current_setting('request.headers', true))::json->>'x-forwarded-for', ''), ',', 1);
  exception when others then ip := '';
  end;
  h := md5(coalesce(ip, '') || 'loquinha-envios');
  if (select count(*) from public.envios where ip_hash = h and criado > now() - interval '1 hour') >= 5
     or (select count(*) from public.envios where ip_hash = h and criado > now() - interval '1 day') >= 20 then
    raise exception 'limite de envios';
  end if;
  insert into public.envios (titulo, apelido, autora, ship, classif, status, tags, sinopse, site, wattpad, ao3, capa, ip_hash)
  values (v_titulo, nullif(v_apelido,''), v_autora, nullif(v_ship,''), nullif(v_classif,''), nullif(v_status,''), nullif(v_tags,''),
          v_sinopse, nullif(v_site,''), nullif(v_wp,''), nullif(v_ao3,''), nullif(v_capa,''), h);
  return json_build_object('ok', true);
end $$;

revoke all on function public.enviar_fic(jsonb) from public;
grant execute on function public.enviar_fic(jsonb) to anon;
