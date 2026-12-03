-- v375 (3-dic-2026) · PLAN LOGÍSTICO POR ÍTEM en el Plan de compras
-- Una sola columna nueva en plan_compras. Cada línea guarda su reparto:
--   [{"cant": 6, "sede": "CODIFER Zona Industrial", "pedido": "PED-123"}, ...]
-- Es aditivo: no cambia ni borra nada de lo existente y se puede correr varias veces.
-- Dónde: Supabase → SQL Editor → pegar todo → Run.

alter table public.plan_compras add column if not exists logistica jsonb;

-- Que la API vea la columna de inmediato
notify pgrst, 'reload schema';

-- Verificación: debe devolver una fila «logistica | jsonb»
select column_name, data_type
from information_schema.columns
where table_schema = 'public' and table_name = 'plan_compras' and column_name = 'logistica';
