-- Keep the final values and remove the obsolete columns in one atomic operation.
do $migration$
begin
  lock table public.video_production_videos in access exclusive mode;

  create table app_private.video_production_confirmation_history (
    video_id uuid primary key references public.video_production_videos(id) on delete cascade,
    confirmation_date date,
    confirmation_state text not null
  );
  revoke all on table app_private.video_production_confirmation_history from public, anon, authenticated, service_role;
  alter table app_private.video_production_confirmation_history enable row level security;

  insert into app_private.video_production_confirmation_history (video_id, confirmation_date, confirmation_state)
    select id, "confirmDate", "confirmState" from public.video_production_videos
    where "confirmDate" is not null or "confirmState" <> '待完成';

  alter table public.video_production_videos
    drop constraint video_production_commercial_dates,
    drop constraint video_production_milestone_consistency,
    drop column "confirmDate",
    drop column "confirmState",
    add constraint video_production_commercial_dates check (
      type = '商单' or ("outlineDate" is null and "scriptDate" is null and "videoDate" is null)
    ),
    add constraint video_production_milestone_consistency check (
      ("outlineState" <> '不涉及' or "outlineDate" is null)
      and ("scriptState" <> '不涉及' or "scriptDate" is null)
      and ("videoState" <> '不涉及' or "videoDate" is null)
      and ("publishState" <> '不涉及' or ("expectedPublishDate" is null and "publishDate" is null))
      and (type <> '商单' or "publishDate" is null or "publishState" = '已完成')
    );

  notify pgrst, 'reload schema';
end;
$migration$;
