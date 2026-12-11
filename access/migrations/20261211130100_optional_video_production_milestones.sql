alter table public.video_production_videos
  drop constraint video_production_delivery_dates,
  add column "confirmDate" date check ("confirmDate" between date '0001-01-01' and date '9999-12-31'),
  add column "expectedPublishDate" date check ("expectedPublishDate" between date '0001-01-01' and date '9999-12-31'),
  add column "outlineState" text not null default '待完成' check ("outlineState" in ('待完成','已完成','不涉及')),
  add column "scriptState" text not null default '待完成' check ("scriptState" in ('待完成','已完成','不涉及')),
  add column "videoState" text not null default '待完成' check ("videoState" in ('待完成','已完成','不涉及')),
  add column "confirmState" text not null default '待完成' check ("confirmState" in ('待完成','已完成','不涉及')),
  add column "publishState" text not null default '待完成' check ("publishState" in ('待完成','已完成','不涉及'));

-- Before this migration, publishDate was also used to schedule upcoming releases.
update public.video_production_videos
set "expectedPublishDate" = "publishDate", "publishDate" = null
where status <> '已上线' and "publishDate" is not null;

update public.video_production_videos set "publishState" = '已完成'
where type = '商单' and status = '已上线';

alter table public.video_production_videos
  add constraint video_production_commercial_dates check (
    type = '商单' or ("outlineDate" is null and "scriptDate" is null and "videoDate" is null and "confirmDate" is null)
  ),
  add constraint video_production_milestone_consistency check (
    ("outlineState" <> '不涉及' or "outlineDate" is null)
    and ("scriptState" <> '不涉及' or "scriptDate" is null)
    and ("videoState" <> '不涉及' or "videoDate" is null)
    and ("confirmState" <> '不涉及' or "confirmDate" is null)
    and ("publishState" <> '不涉及' or ("expectedPublishDate" is null and "publishDate" is null))
    and (type <> '商单' or "publishDate" is null or "publishState" = '已完成')
  );

grant insert ("confirmDate","expectedPublishDate","outlineState","scriptState","videoState","confirmState","publishState"),
      update ("confirmDate","expectedPublishDate","outlineState","scriptState","videoState","confirmState","publishState")
  on table public.video_production_videos to authenticated;

notify pgrst, 'reload schema';
