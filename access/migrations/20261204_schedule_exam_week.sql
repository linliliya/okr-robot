-- Upgrade the shared schedules after access/setup.sql. Run the entire file.
-- Keep both existing read policies and the portal's per-program member check.
begin;
set local lock_timeout = '5s';

do $$
begin
  if position('has_app_access' in pg_get_functiondef(
       'public.schedule_require_member(text)'::regprocedure)) = 0 then
    raise exception 'Expected portal membership checks. Verify access/setup.sql before upgrading schedules.';
  end if;
end;
$$;

-- This default also covers legacy imports. The new AI form explicitly sends week 6.
alter table public.schedule_camps
  add column if not exists exam_week integer not null default 7 check (exam_week between 1 and 12);

create table if not exists public.schedule_prompt_library (
  program text primary key check (program = 'ai'),
  prompts jsonb not null check (jsonb_typeof(prompts) = 'array')
);
alter table public.schedule_prompt_library enable row level security;
revoke all on public.schedule_prompt_library from public, anon, authenticated;

create or replace function public.read_schedule_prompt_library(p_program text)
returns jsonb language plpgsql security definer set search_path = '' as $$
begin
  perform public.schedule_require_member(p_program);
  return coalesce((select prompts from public.schedule_prompt_library where program = p_program), '[]'::jsonb);
end;
$$;
revoke all on function public.read_schedule_prompt_library(text) from public, anon, authenticated;
grant execute on function public.read_schedule_prompt_library(text) to authenticated;

create or replace function public.save_schedule_camp(
  p_program text, p_id uuid, p_version integer, p_term integer, p_open_date date, p_skips integer[], p_exam_week integer)
returns jsonb language plpgsql security definer set search_path = '' as $$
declare result public.schedule_camps; normalized integer[];
begin
  perform public.schedule_require_member(p_program);
  if p_skips is null or array_position(p_skips, null) is not null then
    raise exception 'schedule_invalid_skips' using errcode = '22023';
  end if;
  select coalesce(array_agg(distinct n order by n), '{}'::integer[]) into normalized from unnest(p_skips) n;
  if p_id is null then
    insert into public.schedule_camps(program, term, open_date, skips, exam_week, updated_by)
      values(p_program, p_term, p_open_date, normalized, coalesce(p_exam_week, 7), auth.uid()) returning * into result;
  else
    update public.schedule_camps set term = p_term, open_date = p_open_date, skips = normalized,
      exam_week = coalesce(p_exam_week, exam_week), version = version + 1, updated_by = auth.uid(), updated_at = clock_timestamp()
      where id = p_id and program = p_program and version = p_version and deleted_at is null
      returning * into result;
    if not found then raise exception 'schedule_conflict' using errcode = 'P0001'; end if;
  end if;
  return to_jsonb(result);
end;
$$;

-- Older clients do not send an exam week. Their edits preserve the stored selection.
create or replace function public.save_schedule_camp(
  p_program text, p_id uuid, p_version integer, p_term integer, p_open_date date, p_skips integer[])
returns jsonb language sql security invoker set search_path = '' as $$
  select public.save_schedule_camp(p_program, p_id, p_version, p_term, p_open_date, p_skips, null::integer);
$$;

-- Import creates missing terms only. It never overwrites an existing team term
-- or its task progress. One RPC is one transaction, including all task rows.
create or replace function public.import_schedule_camps(p_program text, p_camps jsonb)
returns jsonb language plpgsql security definer set search_path = '' as $$
declare entry jsonb; saved jsonb; task text; normalized integer[];
  inserted_terms integer[] := '{}'; skipped_terms integer[] := '{}';
begin
  perform public.schedule_require_member(p_program);
  if jsonb_typeof(p_camps) is distinct from 'array' or jsonb_array_length(p_camps) > 200 then
    raise exception 'schedule_invalid_import' using errcode = '22023';
  end if;
  for entry in select value from jsonb_array_elements(p_camps) loop
    if jsonb_typeof(entry->'skips') is distinct from 'array'
       or jsonb_typeof(entry->'completed_tasks') is distinct from 'array'
       or jsonb_array_length(entry->'completed_tasks') > 10000 then
      raise exception 'schedule_invalid_import' using errcode = '22023';
    end if;
    select coalesce(array_agg(value::integer), '{}'::integer[]) into normalized
      from jsonb_array_elements_text(entry->'skips');
    begin
      saved := public.save_schedule_camp(p_program, null, null, (entry->>'term')::integer,
        (entry->>'open_date')::date, normalized, (entry->>'exam_week')::integer);
    exception when unique_violation then
      skipped_terms := array_append(skipped_terms, (entry->>'term')::integer);
      continue;
    end;
    for task in select distinct value from jsonb_array_elements_text(entry->'completed_tasks') loop
      perform public.set_schedule_task(p_program, (saved->>'id')::uuid, task, 0, true);
    end loop;
    inserted_terms := array_append(inserted_terms, (entry->>'term')::integer);
  end loop;
  return jsonb_build_object('inserted', inserted_terms, 'skipped', skipped_terms);
end;
$$;

revoke all on function
  public.save_schedule_camp(text,uuid,integer,integer,date,integer[]),
  public.save_schedule_camp(text,uuid,integer,integer,date,integer[],integer),
  public.import_schedule_camps(text,jsonb) from public, anon;
grant execute on function
  public.save_schedule_camp(text,uuid,integer,integer,date,integer[]),
  public.save_schedule_camp(text,uuid,integer,integer,date,integer[],integer),
  public.import_schedule_camps(text,jsonb) to authenticated;

-- PostgREST sees the new signature only after this transaction commits.
notify pgrst, 'reload schema';
commit;
