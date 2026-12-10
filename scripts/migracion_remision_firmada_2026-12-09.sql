-- ═════════════════════════════════════════════════════════════════════════
-- REMISIÓN FIRMADA EN LA OP — 9-dic-2026 (pedido de Andrea)
-- Guarda la foto o el PDF de la remisión firmada por el cliente, por remisión.
-- Es ADITIVO: una tabla nueva y un bucket nuevo. No toca ninguna tabla que ya
-- exista. Se puede correr más de una vez sin dañar nada.
--
-- Dónde se corre: Supabase → SQL Editor → pegar todo → Run.
-- ═════════════════════════════════════════════════════════════════════════

-- 1) Una fila por archivo subido. Una remisión puede tener varias (hoja 1, hoja 2…).
--    `ruta` = lugar del archivo dentro del bucket `remisiones`.
--    `ruta` = 'sin-archivo' → excepción: «no hay firmada», con la razón en `nota`.
--    Nada se borra: quitar un archivo lo marca `anulado`.
create table if not exists remision_soportes (
  id           bigserial primary key,
  remision     text not null,                 -- número tal cual: 26463, 26463-1…
  op_numero    text,                          -- OP a la que pertenece (si la tiene)
  ruta         text not null,
  nombre       text,
  mime         text,
  tamano       integer,
  nota         text,
  subido_por   text,
  subido_at    timestamptz not null default now(),
  anulado      boolean not null default false,
  anulado_por  text,
  anulado_at   timestamptz
);
create index if not exists idx_remsop_remision on remision_soportes(remision);
create index if not exists idx_remsop_op       on remision_soportes(op_numero);

-- 2) RLS — la convención de siempre: lectura con la key pública, escritura SOLO
--    por el proxy (secret key).
do $$
declare p record;
begin
  alter table public.remision_soportes enable row level security;
  for p in select policyname from pg_policies where schemaname='public' and tablename='remision_soportes' loop
    execute format('drop policy %I on public.remision_soportes', p.policyname);
  end loop;
  create policy remision_soportes_solo_lectura on public.remision_soportes for select using (true);
end $$;

-- 3) Bucket PRIVADO para los archivos. Sin políticas de storage: se sube y se ve
--    solo con URL firmada que entrega el proxy. Tope 4 MB por archivo (la
--    plataforma comprime la foto antes de subirla, queda en ~300 KB).
insert into storage.buckets (id, name, public, file_size_limit, allowed_mime_types)
values ('remisiones', 'remisiones', false, 4194304, array['application/pdf','image/jpeg','image/png'])
on conflict (id) do nothing;

-- 4) Comprobación: debe mostrar la tabla con 0 filas y 1 bucket.
select 'tabla remision_soportes' as que, count(*) as cuantos from remision_soportes
union all select 'bucket remisiones', count(*) from storage.buckets where id = 'remisiones';
