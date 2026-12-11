create table if not exists app_private.video_production_viewers (
 user_id uuid primary key references auth.users(id) on delete cascade
);
alter table app_private.video_production_viewers enable row level security;
revoke all on app_private.video_production_viewers from public, anon, authenticated, service_role;

create or replace function public.my_app_access()
returns jsonb language sql stable security definer set search_path = '' as $$
 select coalesce((select jsonb_build_object('allowed',true,'role',s.role,'email',s.email,
   'apps',case when s.role in ('admin','analyst') then
     '["skill-hub","okr","crawler","ai","camp-review","sales-script"]'::jsonb
     else '["skill-hub","okr","crawler","ai"]'::jsonb end
     || case when s.role = 'admin' or exists (
       select 1 from app_private.video_production_viewers v where v.user_id = u.id
     ) then '["video-production"]'::jsonb else '[]'::jsonb end)
 from app_private.staff_access s join auth.users u on lower(u.email)=s.email
 where u.id=auth.uid() and s.active and u.email_confirmed_at is not null
   and (u.banned_until is null or u.banned_until <= now()) and not coalesce(u.is_anonymous,false)),
 '{"allowed":false,"role":null,"apps":[]}'::jsonb);
$$;
-- Keep the existing administrator policy for all mutations.
create policy video_production_viewer_read on public.video_production_videos
 for select to authenticated using ((select public.has_app_access('video-production')));

notify pgrst, 'reload schema';
