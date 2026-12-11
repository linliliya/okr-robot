# 网站维护与发布

内部工具继续使用 [internal.aurange.cn](https://internal.aurange.cn/)。

## AI 编程训练营排期

源代码已迁移到 [ai-camp-schedule](https://github.com/linliliya/ai-camp-schedule)。本仓库通过 Git submodule 引用它，目录仍为 `ai-camp-schedule/`。请在独立仓库创建开发分支并提交 Pull Request，由所有者合并到受保护的 `main`。

已有本地项目可以运行下面的命令初始化或更新该目录。

```sh
git submodule update --init --recursive
```

如果需要拉取 AI 排期最新的已合并版本，运行下面的命令。

```sh
git submodule update --remote ai-camp-schedule
```

## 统一发布

`Publish internal tools` 工作流在本仓库的 `main` 更新时运行，也会每 10 分钟检查一次 AI 排期的 `main`。GitHub 调度可能延迟。需要立即发布时，在本仓库 Actions 中手动运行该工作流。

发现 AI 排期有更新后，工作流会更新本仓库的 submodule 引用，再组装静态文件并发布到 GitHub Pages。线上版本记录在 `/deployment.json`。版本未变化时跳过部署，部署失败后会在后续检查中重试。

Pages 的发布方式为 GitHub Actions。自定义域名和各网站路径保持不变。

发布脚本保留原有排期页面和云同步文件，并按页面引用复制 `task-scripts-data.js`、`task-scripts.js` 和 `prompt-library.js`。缺少上述已引用脚本时发布会停止。正式站隐藏依赖本机服务的随手记入口，本地版保持原样。发布流程不执行独立仓库中的脚本。以后增加静态资源时，需要更新发布清单和打包测试。

## 权限

员工只需加入 AI 排期仓库。本仓库及其发布流程由所有者管理，不需要向员工提供写入权限或跨仓库凭证。

两个仓库当前均为公开仓库，本次隔离控制修改权限。其他网站仍在本仓库，后续可逐个迁移。旧版本仍保留在 Git 历史中。

## 多人共享排期

AI 排期和爬虫排期共用 Supabase 项目中的 `schedule_camps`、`schedule_tasks`，通过 `program` 区分两类训练营。账号和权限统一由 `access/setup.sql` 管理，排期不依赖运营分析成员身份。数据表开启行级权限，写入只允许经过带成员检查及版本检查的数据库函数。

页面通过实时订阅读取变化，每 15 秒补查一次。编辑时保留打开表单那一刻的版本号，发生冲突时让用户核对，避免覆盖别人的修改。

全新安装先运行 `camp-schedule/setup.sql`，再按下方说明配置统一账号权限，最后应用 [考试周和提示词库迁移](access/migrations/20261204_schedule_exam_week.sql)。已有统一权限的项目直接应用增量迁移。请勿单独重跑任一排期仓库的初始化脚本，否则会覆盖主站的排期授权规则。

旧 `localStorage` 和旧分享链接只作为导入来源。导入必须由用户点击，且只新增云端不存在的期数，不覆盖团队已有记录。本机旧数据不删除。

OKR 通知及其他工具的业务数据保持原样。

## AI 排期第 13 周结营与考试周升级

团队数据库已于 2026 年 12 月 4 日应用迁移 `20261204031321_schedule_exam_week_and_ai_prompt_library`。该迁移保留主站的成员判断和两张排期表的读取规则。升级前后已核对营期原有字段、任务记录、员工名单和权限规则，内容一致。

- 全部营期采用第 13 周结营，由新版客户端根据开营日期和休息周计算。无需改写开营日期。
- 已有营期的考试周默认是第 7 周。新版 AI 表单新建时预选第 6 周。旧版页面和爬虫排期仍可使用原保存接口，编辑其他字段会保留已经选择的考试周。
- 提示词库初始为空。班主任可用独立仓库的导入脚本从本地原文生成数据。已有数据库写入权限的人可直接导入，也可通过内部渠道将生成的文件交给管理员核对和导入。导入后确认网页能读取 12 份。原文和导入文件不提交到公开仓库。
- 合并 AI 排期 PR #4 前，先将兼容新旧版本的发布脚本部署到主站。合并后检查正式站的话术、提示词库及排期保存。
- 用班主任账号在新版客户端核对目标期次，保持原开营日期，按实际安排选第 6 周并保存。刷新后核对考试周和已完成任务。若需回退页面，可保留兼容旧客户端的数据库升级，避免丢失新设置。

## 账号权限发布

先应用 `access/setup.sql` 并录入授权名单，再发布主站的登录和权限入口。AI 排期引用主站 `/access/` 资源，需等主站上线后合并 AI 排期更新。注册保持无需邮箱验证。账号名单只存云端私有表，名单管理入口只对管理员开放。

## 短视频制作台

[正式看板](https://internal.aurange.cn/video-production/) 使用统一登录和 Supabase。管理员可管理视频，获准观看的员工可用已有账号在「业务工作台」进入看板和日历。数据库行级策略分别控制读取和写入。

安装时先配置统一账号，再依次应用[制作台数据库迁移](access/migrations/20261211112303_video_production_board.sql)、[商单环节与发布排期迁移](access/migrations/20261211130100_optional_video_production_milestones.sql)、[移除视频确认迁移](access/migrations/20261211130952_retire_video_confirmation.sql)和[只读授权迁移](access/migrations/20261211133141_video_production_viewers.sql)。Pages 工作流会将前端组装为团队版。正式版记录存放在 `public.video_production_videos`，本机启动器继续使用 SQLite。两处记录分别保存。

员工观看名单存放在私有表 `app_private.video_production_viewers`。授权时绑定已有统一账号的用户 ID，该账号还须在有效员工名单中。
