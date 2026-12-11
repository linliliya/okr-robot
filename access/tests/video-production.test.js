const test = require('node:test');
const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const { PGlite } = require('@electric-sql/pglite');

const migrations = path.join(__dirname, '../migrations');
function migration(suffix) {
  const filename = fs.readdirSync(migrations).find(name => name.endsWith(suffix));
  return fs.readFileSync(path.join(migrations, filename), 'utf8');
}

test('commercial milestones can be completed or skipped without dates and planned releases survive migration', async () => {
  const db = new PGlite();
  try {
    await db.exec(`create role anon; create role authenticated; create role service_role;
      create schema app_private;
      create function public.is_access_admin() returns boolean language sql as $$ select true $$;`);
    await db.exec(migration('_video_production_board.sql'));
    await db.exec(`insert into public.video_production_videos
      (title,type,status,"outlineDate","scriptDate","videoDate","publishDate")
      values ('A','商单','剪辑中','2026-12-05','2026-12-08','2026-12-10','2026-12-12'),
             ('B','商单','已上线','2026-12-05','2026-12-08','2026-12-10','2026-12-11')`);
    await db.exec(migration('_optional_video_production_milestones.sql'));
    await db.exec('set role authenticated');
    const old = await db.query(`select title,"expectedPublishDate"::text expected,"publishDate"::text actual,"publishState" state
      from public.video_production_videos order by title`);
    assert.deepEqual(old.rows, [
      {title:'A', expected:'2026-12-12', actual:null, state:'待完成'},
      {title:'B', expected:null, actual:'2026-12-11', state:'已完成'}
    ]);
    const created = await db.query(`insert into public.video_production_videos
      (title,type,status,"outlineState","scriptState","confirmDate","expectedPublishDate")
      values ('C','商单','脚本中','不涉及','已完成','2026-12-15','2026-12-16') returning id,version`);
    const {id, version} = created.rows[0];
    await db.exec(`update public.video_production_videos set "confirmState"='已完成' where title='A'`);
    const before = await db.query(`select to_jsonb(v) - 'confirmDate' - 'confirmState' as record
      from public.video_production_videos v order by id`);

    await db.exec('reset role');
    await db.exec(migration('_retire_video_confirmation.sql'));
    const archived = await db.query(`select v.title, h.confirmation_date::text as date, h.confirmation_state as state
      from app_private.video_production_confirmation_history h
      join public.video_production_videos v on v.id = h.video_id order by v.title`);
    assert.deepEqual(archived.rows, [
      {title:'A', date:null, state:'已完成'},
      {title:'C', date:'2026-12-15', state:'待完成'}
    ]);
    const privateTable = await db.query(`select relrowsecurity from pg_class
      where oid = 'app_private.video_production_confirmation_history'::regclass`);
    assert.equal(privateTable.rows[0].relrowsecurity, true);
    await db.exec('set role authenticated');
    await assert.rejects(db.query('select * from app_private.video_production_confirmation_history'), e => e.code === '42501');
    const after = await db.query('select to_jsonb(v) as record from public.video_production_videos v order by id');
    assert.deepEqual(after.rows, before.rows);

    const updated = await db.query(`update public.video_production_videos set "publishState"='已完成',
      "publishDate"='2026-12-17' where id=$1 and version=$2 returning version,"expectedPublishDate"::text expected`,[id,version]);
    assert.deepEqual(updated.rows, [{version:2,expected:'2026-12-16'}]);
    const stale = await db.query('update public.video_production_videos set "videoState"=$1 where id=$2 and version=$3 returning id',['已完成',id,version]);
    assert.equal(stale.rows.length,0);
    await assert.rejects(db.query('update public.video_production_videos set "outlineDate"=current_date where id=$1',[id]), e => e.code === '23514');
    await db.exec(`insert into public.video_production_videos (title,type,status) values ('D','商单','规划中')`);
    await db.query('delete from public.video_production_videos where id=$1',[id]);
    await db.exec('reset role');
    const removed = await db.query('select video_id from app_private.video_production_confirmation_history where video_id=$1',[id]);
    assert.equal(removed.rows.length,0);

  } finally {
    await db.close();
  }
});
