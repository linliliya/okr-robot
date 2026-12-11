-- Central access already owns the administrator roster and its identity check.
create table public.video_production_videos (
  id uuid primary key default gen_random_uuid(),
  version integer not null default 1,
  title text not null check (title ~ '[^[:space:]]'),
  type text not null check (type in ('商单', '日常')),
  status text not null check (status in ('规划中', '大纲中', '脚本中', '录音录屏中', '剪辑中', '待上线', '已上线')),
  "outlineDate" date,
  "scriptDate" date,
  "videoDate" date,
  "publishDate" date,
  notes text not null default '',
  created_at timestamptz not null default now(),
  constraint video_production_delivery_dates check (
    (type = '商单' and "outlineDate" is not null and "scriptDate" is not null and "videoDate" is not null)
    or
    (type = '日常' and "outlineDate" is null and "scriptDate" is null and "videoDate" is null)
  ),
  constraint video_production_calendar_dates check (
    least("outlineDate", "scriptDate", "videoDate", "publishDate") >= date '0001-01-01'
    and greatest("outlineDate", "scriptDate", "videoDate", "publishDate") <= date '9999-12-31'
  )
);
create index video_production_created_at_idx on public.video_production_videos (created_at desc, id desc);

alter table public.video_production_videos enable row level security;
revoke all on table public.video_production_videos from public, anon, authenticated, service_role;
grant select, delete on table public.video_production_videos to authenticated;
grant insert (title, type, status, "outlineDate", "scriptDate", "videoDate", "publishDate", notes),
      update (title, type, status, "outlineDate", "scriptDate", "videoDate", "publishDate", notes)
  on table public.video_production_videos to authenticated;

create policy video_production_admin on public.video_production_videos
  for all to authenticated
  using ((select public.is_access_admin()))
  with check ((select public.is_access_admin()));

create function app_private.bump_video_production_version() returns trigger
language plpgsql security invoker set search_path = '' as $$
begin
  new.version := old.version + 1;
  return new;
end;
$$;
revoke all on function app_private.bump_video_production_version() from public, anon, authenticated, service_role;
create trigger video_production_version before update on public.video_production_videos
  for each row execute function app_private.bump_video_production_version();

notify pgrst, 'reload schema';
