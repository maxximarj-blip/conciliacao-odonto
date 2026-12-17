-- =====================================================================
--  ATUALIZAÇÃO 2026.12.17: pagar pendência de um mês em outra competência
--  Supabase → SQL Editor → cole e rode UMA vez.
-- =====================================================================
create table if not exists public.pendencias_pagas (
  id                     uuid primary key default gen_random_uuid(),
  origem_conciliacao_id  uuid not null references public.conciliacoes(id) on delete cascade,
  origem_competencia     date not null,
  destino_competencia    date not null,
  linha_id               text not null,
  guia                   text,
  atendimento            text,
  paciente               text,
  procedimento           text,
  motivo                 text,
  dentista_id            uuid references public.dentistas(id),
  valor                  numeric(14,2) not null default 0,
  criado_por             text,
  criado_em              timestamptz not null default now(),
  unique (origem_conciliacao_id, linha_id)
);
create index if not exists pendencias_pagas_destino_idx on public.pendencias_pagas (destino_competencia);
alter table public.pendencias_pagas enable row level security;

-- só entra ou sai de uma competência que não está fechada
create or replace function public.destino_aberto(p_comp date) returns boolean language sql stable security definer set search_path = public as $$
  select not exists (select 1 from public.conciliacoes where competencia = p_comp and status = 'fechada');
$$;
drop policy if exists ler_pendencias_pagas on public.pendencias_pagas;
create policy ler_pendencias_pagas on public.pendencias_pagas for select to authenticated using (true);
drop policy if exists inserir_pendencias_pagas on public.pendencias_pagas;
create policy inserir_pendencias_pagas on public.pendencias_pagas for insert to authenticated with check (public.destino_aberto(destino_competencia));
drop policy if exists apagar_pendencias_pagas on public.pendencias_pagas;
create policy apagar_pendencias_pagas on public.pendencias_pagas for delete to authenticated using (public.destino_aberto(destino_competencia));
revoke all on public.pendencias_pagas from anon;
grant select, insert, delete on public.pendencias_pagas to authenticated;

notify pgrst, 'reload schema';
