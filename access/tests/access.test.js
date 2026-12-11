const test=require('node:test');const assert=require('node:assert/strict');const fs=require('node:fs');const path=require('node:path');
const {PGlite}=require('@electric-sql/pglite');const {JSDOM}=require('jsdom');const common=require('../common.js');
const read=f=>fs.readFileSync(path.join(__dirname,'..',f),'utf8');
test('safe return URLs and access decisions',()=>{
 assert.equal(common.safeNext('https://evil.example/x','https://internal.example'),'/');
 assert.equal(common.safeNext('//evil.example','https://internal.example'),'/');
 assert.equal(common.safeNext('/ai-camp-schedule/#1:2030-01-01','https://internal.example'),'/ai-camp-schedule/#1:2030-01-01');
 assert.equal(common.safeNext('/access/login.html','https://internal.example'),'/');
 assert.equal(common.safeNext('/access/admin.html','https://internal.example'),'/access/admin.html');
 assert.equal(common.permits({allowed:true,role:'staff',apps:['ai']},'ai'),true);
 assert.equal(common.permits({allowed:true,role:'analyst',apps:['ai']},'admin'),false);
 assert.equal(common.permits({allowed:false,role:'admin',apps:['ai']},'ai'),false);
});
test('page gate hides unauthorized systems and never unlocks on network failure',async()=>{
 for(const mode of ['staff','admin','denied','offline']){
  const d=new JSDOM('<html data-access="pending"><body><main>Private data</main><a data-app-link="admin">Admin</a></body></html>',{url:'https://internal.example/',runScripts:'outside-only'});const w=d.window;
  Object.defineProperty(w.document,'currentScript',{value:{dataset:{app:mode==='denied'?'sales-script':'portal'}}});
  w.INTERNAL_ACCESS_CONFIG={url:'x',key:'y'};w.AccessCommon=common;
  w.supabase={createClient:()=>({auth:{getSession:async()=>({data:{session:{user:{id:'x'}}}}),onAuthStateChange:()=>{},signOut:async()=>{}},rpc:async()=>mode==='offline'?{error:{message:'offline'}}:{data:{allowed:true,role:mode,apps:['ai']}}})};
  w.eval(read('gate.js'));const ok=await w.InternalAccess.ready;
  assert.equal(ok,['staff','admin'].includes(mode));assert.equal(w.document.documentElement.dataset.access,ok?'ready':'blocked');
  if(ok)assert.equal(w.document.querySelector('a').hidden,mode!=='admin');
  else assert.ok(w.document.getElementById('access-message'));
  w.close();
 }
});
test('database allowlist, role isolation, session revocation and email identity protections',async t=>{
 const pg=new PGlite();const ids=['00000000-0000-0000-0000-000000000001','00000000-0000-0000-0000-000000000002','00000000-0000-0000-0000-000000000003','00000000-0000-0000-0000-000000000004'];
 try{
 await pg.exec(`create role anon;create role authenticated;create role service_role;create schema auth;create schema storage;
 create table auth.users(id uuid primary key,email text,email_confirmed_at timestamptz,banned_until timestamptz,is_anonymous boolean default false);
 create table auth.refresh_tokens(user_id varchar,revoked boolean default false);create table auth.sessions(user_id uuid,not_after timestamptz);
 create function auth.uid() returns uuid language sql stable as $$select nullif(current_setting('request.jwt.claim.sub',true),'')::uuid$$;
 grant usage on schema auth,public to anon,authenticated;
 create table public.profiles(id uuid);create table public.skills(id bigint,downloads int,source_type text);create table public.versions(id bigint);
 create table public.camp_review_members(email text);create table public.sales_members(email text);
 create table public.camp_cohorts(id int);create table public.sales_scripts(id int);
 create table storage.objects(bucket_id text);
 create function public.is_camp_review_member() returns boolean language sql as $$select false$$;
 create function public.is_sales_member() returns boolean language sql as $$select false$$;
 insert into auth.users(id,email,email_confirmed_at) values('${ids[0]}','owner@example.test',now()),('${ids[1]}','analyst@example.test',now()),('${ids[2]}','staff@example.test',now()),('${ids[3]}','old@example.test',now());
 insert into auth.sessions(user_id)values('${ids[2]}');insert into auth.refresh_tokens(user_id)values('${ids[2]}');
 grant select,insert,update,delete on all tables in schema public to authenticated;
 alter table public.skills enable row level security;create policy existing_open on public.skills for all to authenticated using(true)with check(true);
 alter table public.camp_cohorts enable row level security;create policy existing_member on public.camp_cohorts for all to authenticated using(public.is_camp_review_member()) with check(public.is_camp_review_member());
 alter table public.sales_scripts enable row level security;create policy existing_member on public.sales_scripts for all to authenticated using(public.is_sales_member()) with check(public.is_sales_member());
 insert into public.skills values(1,0,'upload');insert into public.camp_cohorts values(1);insert into public.sales_scripts values(1);`);
 await pg.exec(fs.readFileSync(path.join(__dirname,'../../camp-schedule/setup.sql'),'utf8'));
 await pg.exec(read('setup.sql'));await pg.exec(read('setup.sql'));
 await pg.exec("insert into app_private.staff_access(email,role)values('owner@example.test','admin'),('analyst@example.test','analyst'),('staff@example.test','staff'),('new@example.test','staff')");
 const as=async(id,role='authenticated')=>{await pg.exec('reset role');await pg.query("select set_config('request.jwt.claim.sub',$1,false)",[id]);await pg.exec('set role '+role);};
 const rpc=async(n,args=[],casts=[])=> (await pg.query(`select public.${n}(${args.map((_,i)=>'$'+(i+1)+(casts[i]?'::'+casts[i]:'')).join(',')}) as value`,args)).rows[0].value;
 await as('','anon');await assert.rejects(rpc('my_app_access'),e=>e.code==='42501');assert.equal(await rpc('can_register_email',[' NEW@EXAMPLE.TEST ']),true);assert.equal(await rpc('can_register_email',['stranger@example.test']),false);
 await as(ids[3]);assert.equal((await rpc('my_app_access')).allowed,false);assert.equal((await pg.query('select * from skills')).rows.length,0);await assert.rejects(rpc('increment_downloads',[1]),e=>e.code==='42501');
 await as(ids[2]);assert.equal((await rpc('my_app_access')).role,'staff');assert.equal((await pg.query('select * from skills')).rows.length,1);
 assert.equal((await pg.query('select * from camp_cohorts')).rows.length,0);assert.equal((await pg.query('select * from sales_scripts')).rows.length,0);
 assert.deepEqual((await rpc('schedule_snapshot',['ai'])).camps,[]);await assert.rejects(rpc('list_staff_access'),e=>e.code==='42501');await assert.rejects(rpc('set_staff_access',['new@example.test','analyst',true]),e=>e.code==='42501');
 await t.test('video board viewers can read with their staff account while writes stay administrator-only',async()=>{
  await pg.exec('reset role');
  await pg.exec(read('migrations/20261211112303_video_production_board.sql'));
  const viewerMigration = fs.readdirSync(path.join(__dirname,'../migrations')).find(name => name.endsWith('_video_production_viewers.sql'));
  await pg.exec(read('migrations/' + viewerMigration));

  await as(ids[0]);
  assert.equal(await rpc('has_app_access',['video-production']),true);
  const createVideo = () => pg.query("insert into public.video_production_videos(title,type,status) values ('示例','日常','规划中') returning id");
  const video = (await createVideo()).rows[0].id;
  const readVideos = () => pg.query('select id from public.video_production_videos');
  const editVideo = () => pg.query("update public.video_production_videos set notes='修改' where id=$1 returning id",[video]);
  const removeVideo = () => pg.query('delete from public.video_production_videos where id=$1 returning id',[video]);

  await as(ids[1]);
  assert.equal(await rpc('has_app_access',['video-production']),false);
  assert.deepEqual((await readVideos()).rows,[]);
  await as(ids[2]);
  const originalAccess = await rpc('my_app_access');
  assert.equal(originalAccess.apps.includes('video-production'),false);
  assert.deepEqual((await readVideos()).rows,[]);
  await pg.exec('reset role');
  await pg.query('insert into app_private.video_production_viewers(user_id) values ($1)',[ids[2]]);
  await pg.exec(read('setup.sql'));
  await as(ids[2]);
  assert.deepEqual(await rpc('my_app_access'),{...originalAccess,apps:[...originalAccess.apps,'video-production']});
  assert.deepEqual((await readVideos()).rows,[{id:video}]);
  await assert.rejects(pg.query('select user_id from app_private.video_production_viewers'),e=>e.code==='42501');
  await assert.rejects(createVideo(),e=>e.code==='42501');
  assert.deepEqual((await editVideo()).rows,[]);
  assert.deepEqual((await removeVideo()).rows,[]);

  await as('','anon');
  await assert.rejects(readVideos(),e=>e.code==='42501');
  await pg.exec('reset role');
  await pg.query('update app_private.staff_access set active=false where email=$1',['staff@example.test']);
  await as(ids[2]);
  assert.equal(await rpc('has_app_access',['video-production']),false);
  assert.deepEqual((await readVideos()).rows,[]);
  await pg.exec('reset role');
  await pg.query('delete from app_private.video_production_viewers where user_id=$1',[ids[2]]);
  await pg.query('update app_private.staff_access set active=true where email=$1',['staff@example.test']);
  await as(ids[2]);
  assert.deepEqual(await rpc('my_app_access'),originalAccess);
  assert.deepEqual((await readVideos()).rows,[]);
  await as(ids[0]);
  assert.deepEqual((await editVideo()).rows,[{id:video}]);
  assert.deepEqual((await removeVideo()).rows,[{id:video}]);
 });
 await t.test('exam week upgrade preserves team schedules, legacy clients and staff access',async()=>{
  const migration=read('migrations/20261204_schedule_exam_week.sql');
  const upgrade=async()=>{
   await pg.exec('reset role');
   await pg.exec(migration);
   await as(ids[2]);
  };
  const save=(...args)=>rpc('save_schedule_camp',args);
  const snapshot=program=>rpc('schedule_snapshot',[program]);
  const prompts=()=>rpc('read_schedule_prompt_library',['ai']);
  const date='2026-10-18';
  const key='open|all|创建本期课程';
  const ai=await save('ai',null,null,1,date,[3]);
  const crawler=await save('crawler',null,null,1,date,[]);
  const task=await rpc('set_schedule_task',['ai',ai.id,key,0,true]);

  await upgrade();
  assert.deepEqual(await snapshot('ai'),{camps:[{...ai,exam_week:7}],tasks:[task]});
  assert.deepEqual(await prompts(),[]);
  const updated=await save('ai',ai.id,ai.version,1,date,[3],6);
  assert.equal(updated.exam_week,6);
  const legacy=await save('ai',ai.id,updated.version,1,date,[3,5]);
  assert.equal(legacy.exam_week,6);
  assert.equal(legacy.open_date,date);
  assert.deepEqual(legacy.skips,[3,5]);
  const changed=await save('crawler',crawler.id,crawler.version,1,date,[2]);
  assert.deepEqual(changed.skips,[2]);

  // Reapplying after real edits and a separate prompt import must preserve both.
  const library=[{title:'测试课程',body:'# 测试正文'}];
  await pg.exec('reset role');
  await pg.query("insert into schedule_prompt_library(program,prompts) values('ai',$1)",[JSON.stringify(library)]);
  await upgrade();
  assert.deepEqual(await prompts(),library);
  assert.deepEqual(await snapshot('ai'),{camps:[legacy],tasks:[task]});
  assert.deepEqual(await snapshot('crawler'),{camps:[changed],tasks:[]});
  assert.deepEqual((await pg.query('select task_key from schedule_tasks')).rows,[{task_key:key}]);

  const entry={open_date:'2026-11-15',skips:[],completed_tasks:[key]};
  const imported=await rpc('import_schedule_camps',['ai',JSON.stringify([
   {...entry,term:1,exam_week:4},{...entry,term:2,exam_week:5},{...entry,term:3}
  ])]);
  assert.deepEqual(imported,{inserted:[2,3],skipped:[1]});
  const {camps,tasks}=await snapshot('ai');
  assert.deepEqual(camps[0],legacy);
  assert.deepEqual(camps.map(c=>[c.term,c.exam_week]),[[1,6],[2,5],[3,7]]);
  assert.equal(tasks.length,3);
  for(const camp of camps)assert.ok(tasks.some(row=>row.camp_id===camp.id&&row.task_key===key&&row.completed));
 });
 await as(ids[1]);assert.equal((await pg.query('select * from camp_cohorts')).rows.length,1);assert.equal((await pg.query('select * from sales_scripts')).rows.length,1);
 await assert.rejects(pg.query("insert into camp_review_members values('stranger@example.test')"),e=>e.code==='42501');await assert.rejects(rpc('add_sales_member',['stranger@example.test']),e=>e.code==='42501');
 await assert.rejects(rpc('set_staff_access',['new@example.test','analyst',true]),e=>e.code==='42501');
 await as(ids[0]);assert.equal((await rpc('list_staff_access')).length,4);await assert.rejects(rpc('set_staff_access',['owner@example.test','staff',false]),e=>e.code==='42501');
 await rpc('set_staff_access',['staff@example.test','staff',false]);
 await as(ids[2]);assert.equal((await rpc('my_app_access')).allowed,false);await assert.rejects(rpc('schedule_snapshot',['ai']),/schedule_members_only/);
 await pg.exec('reset role');assert.equal((await pg.query('select revoked from auth.refresh_tokens')).rows[0].revoked,true);assert.ok((await pg.query('select not_after from auth.sessions')).rows[0].not_after);
 await assert.rejects(pg.exec("insert into auth.users(id,email) values(gen_random_uuid(),'stranger@example.test')"),/名单/);
 await assert.rejects(pg.exec("insert into auth.users(id,email) values(gen_random_uuid(),'staff@example.test')"),/名单/);
 await pg.exec("insert into auth.users(id,email,email_confirmed_at)values(gen_random_uuid(),'new@example.test',now())");
 await assert.rejects(pg.exec("update auth.users set email='owner@example.test' where email='new@example.test'"),/不能自行更改/);
 }finally{await pg.close();}
});
