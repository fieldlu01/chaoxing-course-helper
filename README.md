# 超星学习通课程资源助手

> 超星学习通（Chaoxing / 泛雅）课程资源扫描与下载油猴脚本。自动读取整门课程的文档、教学视频与作业/考试/随堂练习，按课程目录树分组，一键下载或导出。

[![License: AGPL-3.0](https://img.shields.io/badge/license-AGPL--3.0-blue.svg)](LICENSE)
[![Version](https://img.shields.io/badge/version-1.0.0.1-green.svg)]()
![Platform](https://img.shields.io/badge/platform-Tampermonkey%20%7C%20ScriptCat-orange)

- 仓库地址：<https://gitee.com/fieldlu/chaoxing-course-helper>
- 脚本图标：学习通官方 icon（`http://pan-yz.chaoxing.com/favicon.ico`）
- 脚本文件：`chaoxing-course-downloader.user.js`
- 版本：`1.0.0.1`

## 安装与更新

安装 Tampermonkey 或脚本猫后，点击[安装最新版](https://gitee.com/fieldlu/chaoxing-course-helper/raw/master/chaoxing-course-downloader.user.js)，确认安装并刷新课程页。当前版本号调整为 `1.0.0.1`。已安装更高版本的用户请通过上方链接手动覆盖安装。

![青绿山水版资源面板（模拟数据）](docs/panel.png)

## 使用

打开任意课程页面（章节学习页 `studentstudy`、课程主页 `mycourse/stu`、资料页都可以），右下角出现「课程资源」面板。

- **自动扫描**：进入课程页即自动读取整门课程（章节树 → 每章课件 → 资料区递归 → 作业 → 考试 → 随堂练习），无需手动点。结果缓存 6 小时，页内切换（章节/资料/作业/任务）也会自动补扫；缓存未过期时秒开，点右上「扫描」可强制刷新。
- **文档**：按 PDF / PPT / Word / 表格 筛选，单个下载或勾选后批量下载；下载中显示百分比与进度条。
- **视频**：列出教学视频（含时长、大小），点击下载交给浏览器；大文件建议用「复制链接」丢给 IDM / Motrix / aria2。
- **题目**：章节测验 / 作业 / 考试 / 随堂练习都可整卷导出为 **.docx**（题干＋选项＋标准答案＋我的作答＋解析），导出字段可在「题目」页自由组合。

面板可**拖动**、**八向拉伸**、可收起，尺寸/位置/选中标签都会记住。



- 目录标题右侧可直接下载或导出整章，包含当前搜索和筛选范围内的子目录，无需展开。已完成或正在处理的资源自动跳过。需要重新导出时点击单项按钮。
- 队列同时运行两项。暂停和取消仅作用于尚未启动的任务。重试失败将处理三个分类的失败项。
- 在题目页选择 Word 或 Markdown，再选择导出字段。加入队列时保存这次选择。
- 参考 [Wxc-creator/chaoxing-downloader](https://github.com/Wxc-creator/chaoxing-downloader/blob/HEAD/chaoxing-downloader.user.js) 的目录递归收集和整目录下载交互，在本脚本中由统一队列调度。另对照 [ChaoxingDownload FusionEdition](https://github.com/KenXK/ChaoxingDownload_FusionEdition) 保留每项独立下载与复制链接入口。

### 随堂练习与搜索

搜索名称、章节或题目类型后，全选和批量操作仅针对当前筛选结果。切换分类时清空搜索。右上角「打赏作者」会在新标签页打开爱发电。

针对 [#IL2SH2](https://gitee.com/fieldlu/chaoxing-course-helper/issues/IL2SH2)，请在题目页勾选「标准答案」。导出后的「标答 3/5」表示 5 道题中识别出 3 道标准答案，和得分无关。若结果页可见而文件缺失，请反馈题型和脱敏后的字段结构，无需提供账号或请求头。

参考 [OCS AnswerUtil](https://github.com/ocsjs/ocsjs/blob/main/cdn/chaoxing/AnswerUtil-1.0.0.js) 的精确匹配思路，仅对能明确对应的选项标记展开文本。保留个人作答与标准答案的区别。

## 能力边界

| 资源 | 支持 | 说明 |
|---|---|---|
| 章节 PPT / PDF / Word | ✅ 下载 | 走平台自己的预览签名直链 |
| 资料区文件（含子文件夹递归） | ✅ 下载 | `type=1&dataName&dataId` 逐层遍历，最多 40 个目录 |
| 教学视频（章节 + 资料区） | ✅ 下载 | `/ananas/status/<objectid>` 取签名 mp4 |
| 章节测验 / 课内作业 | ✅ 导出 DOCX | `iframe.ans-work-module` 的 `workid` → `/mooc-ans/api/work`（需 `ktoken` + `enc` + `courseid`，缺一 403）302 到「已批阅」卷：题干、选项、标准答案、我的作答、解析 |
| 作业题目 | ✅ 导出 DOCX | `/mooc2/work/view`：文本切分题干 + 我的答案 + 标准答案 |
| 考试题目 | ✅ 导出 DOCX | `/exam-ans/exam/test/reVersionPaperMarkContentNew`：题干 + 我的答案 + 正确答案 + 知识点 |
| 随堂练习 | ✅ 导出 DOCX | 任务页 `li[activetype=42]` 列表 + `/v2/apis/studentQuestion/getAnswerResult` 接口：题干、选项、标准答案（逐空）、我的作答、得分 |

## 面板拉伸

面板四边与四角都是把手（右下角有对角标），按住任意一边拖动即可调整大小：

- 最小 320 × 220，最大不超过视口（留 8px 边距）
- 拉伸期间改成 flex 列布局，中间的资源列表自动吃掉剩余高度，列表内部滚动，标题栏/工具栏不跟着变形
- 尺寸与位置写入 `GM_setValue`，刷新、切页、收起再展开都保留
- **双击右下角角标**恢复默认大小
- 拖动标题栏移动、拖动边角改大小，两种操作互不干扰
- 点击页脚版本号检查更新。顶栏「扫描」读取整门课程，「刷新」只读取当前页面。

> 实现参照 jQuery UI `resizable` 的八向 `handles` + `dx/dy` + `_respectSize` 约束模型（拖动西/北边时同步位移，触到最小尺寸把对侧钉住），没有引入依赖。

## 排序与分组（目录树）

- **按章节**（默认）：按课程原始结构做目录树，一级 / 二级 / 三级逐层缩进，编号 `01` → `01.1` → `01.1.1`。
  - 章节：`01 概述` → `01.1 发展背景` → 课件
  - 资料：`01 资料` → `01.2 实习` → `01.2.1 实验_蓝牙通讯` → 文件
  - 章节测验：`1 改革开放拉开大幕` 下的 `课前测验1` / `课后练习1`
  - 题目：`作业` / `考试` / `随堂练习`
- **按名称**：点工具栏「按章节」切换为按文件名平铺排序。
- 每一层标题都可点击折叠/展开，标题栏吸顶，右侧数字是该层含子层后的总条目数；底部「全部折叠 / 全部展开」一键处理。

## 导出 Word 或 Markdown

题目（作业 / 考试 / 随堂练习）默认导出 **.docx**，用与小雅辅助工具相同的 `docx@7.1.0` 库（`@require` 自动加载），直接由结构化题目生成 OOXML，不经过 Markdown 中转：

- 标题 + 类型/状态/题量元信息
- 每题：题号 + 题型 + 分值（加粗小标题）、题干、选项、标准答案（绿）、我的作答（蓝）、解析（灰）
- 正文字体宋体 11pt，可直接在 Word / WPS 里继续编辑

`docx` 库按 **裸标识符 → `window` → `unsafeWindow` → `globalThis`** 依次查找（部分脚本管理器的 `@require` 只注入沙箱作用域，`window.docx` 取不到），全都没有时再依次从 `cdn.jsdmirror.com` → `cdn.jsdelivr.net` → `unpkg.com` 现拉一次并缓存。三者全失败才退回导出 Markdown，并在状态栏写明原因。

## 导出字段自由组合

题目页的筛选行变成四个开关：**题目 / 标准答案 / 我的作答 / 解析**。想只要题干就关掉后三个，想对答案就只留「标准答案」，选择会记住。至少保留一个字段。选择「MD」即可直接导出 Markdown。

## 界面

国风纸本样式：米色宣纸底、朱砂印章与标签、宋体标题、细线分栏；不跟随系统深色模式，始终与学习通的浅色页面协调。支持拖动、收起、记忆筛选与标签位置。

## 借鉴与差异

同类开源脚本可参考：

- [Fiatnorm/Chaoxing-PDF-Dumper](https://github.com/Fiatnorm/Chaoxing-PDF-Dumper)：章节批量扫描、按章节勾选、复制接口 JSON
- [hzb666/ChaoXingDownload](https://github.com/hzb666/ChaoXingDownload)：ppt/doc/pdf/mp4/flv/mp3/avi 多类型支持
- [RytterMohn/chaoxingDownload](https://github.com/RytterMohn/chaoxingDownload)：XHR 下载 + 进度条、从 `fn=` 取真实文件名
- [gandizm/ChaoXingDownload](https://github.com/gandizm/ChaoXingDownload)：章节内不可下载资料的取流思路

本脚本在这些思路之上补了三件事：**资料区文件夹递归**、**考试题目导出**、**带直链复制的国风面板**；下载不依赖浏览器弹窗，走预览页流式取回，能显示百分比。

## 实现要点

- **发现**：`iframe.ans-attach-online[data]`（章节附件）、`[onclick*=toOpen]`（资料列表）、普通文档链接、`window.open` 弹窗链接；MutationObserver 监听动态加载，按 `objectid / dataId / URL` 去重。
- **解析直链**：`objectid` → `/mooc-ans/screen/file?objectid=` 会 302 到 pan-yz 签名预览页，页面内联 `fileinfo` 含 `download` 签名地址；`dataId` → `/mooc2-ans/coursedata/get-preview-url`。
- **下载**：优先在预览 iframe（pan-yz 源）里 `fetch(credentials:'omit')` 流式取回，postMessage 传回顶层保存（能拿到真实文件名与进度）；取不到时用 `GM_xmlhttpRequest` 直取，最后兜底交给浏览器下载器。
- **去重**：面板单例（`data-cxdl` 标记），任务队列按 key 去重，`queued/downloading/done` 状态不再重复入队。
- **文件夹**：资料区根目录 → `afolder` 条目 → `stu-datalist?...&type=1&dataName=&dataId=` 逐层下钻，队列 + visited 去重，最多 40 个目录，行内标注「资料 / 实习 / 实验_GNSS」这样的路径。
- **可取消**：队列运行中底部出现「取消队列」，清空排队项；已在下载的会自然完成。
- **直链**：每行链接图标按钮解析并复制签名直链，便于丢给 IDM / aria2。

## 回归测试记录（2026-11-18）

| 用例 | 结果 |
|---|---|
| 进入课程自动扫描 / 缓存命中 | 通过：122 项，footer 显示「已载入缓存（2 分钟前）」 |
| 目录树分组 + 折叠 | 通过：`01 资料 → 01.2 实习 → 01.2.1 实验_蓝牙通讯` 三级编号 |
| 章节视频识别 | 通过：47 个视频（章节 18 + 资料 29） |
| 视频直链解析（同源） | 通过：`/ananas/status` 47 ms 返回 JSON |
| 视频直链解析（跨域框架代取） | 通过：在 `ananas/modules/video` 框架内同源请求返回 JSON |
| 文档下载（blob 链路） | 通过：签名直链、`1.1.pptx` 解析成功 |
| 随堂练习列表 | 通过：7 场全部列出，状态「已结束」正确 |
| 随堂练习「我的作答」 | 通过：填空逐空、判断映射为「对」、简答取正文 |
| 接口返回 HTML 的容错 | 通过：不再抛 `Unexpected token '<'`，给出可读提示 |

> 浏览器若拦截程序化下载（Edge 默认「询问下载位置」），文件不会落地但面板仍会显示已完成，此时请点该行链接图标复制直链，或把 Edge 下载设置改为「自动保存到默认目录」。

## 已知限制

- 视频清晰度只有平台转码的那一档（多为 `sd.mp4`），原片走 `download` 接口；该接口给的是 `http://`，脚本会自动升级为 `https://`，否则会被混合内容策略拦截导致下载失败。
- 考试导出依赖 `reVersionPaperMarkContentNew` 接口，个别学校若关闭成绩详情，会退化为只导出成绩页信息。
- 视频体积大（本课单集 ≈188 MB），批量下载请自行控制节奏。
- 机构 id（`k=` 参数）默认按 `1730`，个别学校不同，可在脚本 `videoInfo()` 里改。


## 本地验证

在装有 Node.js 和 Edge 的环境下执行：

```sh
npm install --no-save --package-lock=false playwright-core docx@7.1.0
node tests/regression.cjs
```

测试使用模拟课程数据，覆盖解析、导出、筛选、折叠反馈和队列控制。真实课程能否取得标准答案取决于平台返回的内容。

## 更新记录

### 1.0.0.1（2026-12-15，版本号重设）

公告默认展开。点击标题可收起，同一标签页刷新后保留选择。

### 1.1.0.1（2026-12-15）

- 随堂练习分别导出标准答案与个人作答，标注未识别的答案。
- 支持搜索、整章下载、暂停队列和重试失败项。题目可导出为 Word 或 Markdown。
- 折叠与展开提示独立显示在页脚，打赏入口移至右上角。
- 脚本许可更新为 AGPL-3.0。

### 1.0.0.6（2026-11-29）

> 解除 1.0.0.5 的版本冻结：修复得能被已安装脚本的「检查更新」看到，否则只能手动重装。

- **视频进度条不动（本次主修）**：`runVideoTask()` 原来把地址直接丢给 `GM_download`，管理器不回报 `onprogress`，`statusMap.pct` 就永远停在 0——下载其实在跑，界面却是「下载中 0% · 提交下载」一动不动。现在改用 `GM_xmlhttpRequest` 按 `Range` 分块取回（块大小随文件大小取 4 / 8 / 16 MB），每块到手就把「已到手字节 / 总字节」交给 `makeVideoProgress()`，百分比由真实字节数算出，并带速度估算（指数平滑）与约 5 帧/秒的节流；行内细条与页脚「当前 x%」同源刷新。
- **降级链不破**：分块直取 → `GM_download`（同样接了 `onprogress`）→ 浏览器原生下载，任何一级失败自动后退。CDN 不认 `Range` 时，`gmRange()` 在 `onprogress` 里发现响应总量远超本段就立刻 `abort`（不让整包进内存），改按整份收取或交下载器。
- **不再假装 0%**：拿不到总大小就置 `indet`，状态写「已接收 x MB · 速度」，进度条走 `@keyframes cxdl-prog-run` 跑马灯，总量到手立刻切回真实百分比。
- **内存与并发**：分块下载只驻留当前一块，`Blob` 片段由浏览器落到临时区，几百 MB 的视频不会顶爆 JS 堆；并发仍是 `CONCURRENCY = 2`。
- **主页入口**：顶栏「主页」文字按钮（与「更新 / 扫描 / 重读」同一款纸签，去掉箭头与图标字形），新标签打开 <http://fieldlu.top/>（`rel="noopener noreferrer"`）；页脚不再重复放第二个入口。
- **按钮全部重做（中国风纸墨）**：新增一组设计记号 `--paper-hi / --paper-lo / --jin-line / --zhu-hi / --zhu-deep / --seal-shadow / --song`。次按钮是宣纸起凸（渐变 + 内高光 + 墨线），hover 金线描边转朱红；主按钮是朱红渐变 + 柔光 + 米色字（朱印白文）；行内「下载」朱红描边；筛选标签选中即盖朱印；勾选框改为 `appearance:none` 的白宣小方印 + 米色对勾；页脚文字按钮带一道淡朱红细线；更新弹窗按钮与面板同套；悬浮「资源」章加内双线。所有按钮补了 `:active` 压印与 `:focus-visible` 焦点环，禁用态统一降透明度。
- **窄面板适配**：顶栏加按钮后 320px 会被挤成竖排，改用 `.head` 不折行 + 标题省略 + `container-type: inline-size` 容器查询（≤352px 收紧内距与字距），320px 下标题与五个按钮仍完整；状态行 `.sub` 改单行、尾部省略，长文件名/速度不再把「128 MB」折成两行。
- **换行与字号取舍**：`PDF / PPT / Word` 这排筛选标签保留黑体（宋体小字会把拉丁字母压得发虚），其余按钮走宋体以贴合面板的中国风。

### 1.0.0.5（2026-11-24 整合发布 · 版本号冻结于此）

> 这一版把 2026-11-24 当天的全部修复整合在一起发布，`@version` 就停在 `1.0.0.5`，之后只改内容不再升号。

- **章节资源漏抓（重要）**：一章的内容不止一张卡片——课件、视频经常分开存在不同卡片里，接口靠 `num` 区分。旧代码只请求 `num=0`，所以每章只拿到第一张（通常是 PPT），后面的视频整页丢失。现在逐张往后取（`num=0..N`），遇到空页或内容重复的页才停，最多 8 张。新增 `countCardItems()` / `cardSig()` / `collectCardPages()`，`fetchCards()` 的缓存记录多了 `pages` 数组，扫描与测验导出共用。实测《汽车构造》（`courseid=266147472`）：视频 **5 → 106**。
- **资料区补全**：新增 `scanDataArea()`，从「资料」页 `stu-datalist` 起步逐层遍历目录树（`afolder` 递归），教师课件、参考教材、课件、慕课视频一起扫，文件名走 `decodeName()` 解码。实测 157 个文件全读到（pdf 21 / pptx 25 / mp4 103 / 其余 8），Ford发动机.mpg 这类也不再漏（`VIDEO_EXT` 扩到 18 种视频 + 常见音频）。首层读空时自动换鉴权组合重试（`stuenc` / `enc` / 裸参）。
- **资料区重复项（重要）**：`stu-datalist` 会把同一份文件原样输出两遍（桌面表格 + 手机卡片栅格），`name` / `type` / `dataId` / `objectid` 完全一致，旧版按 key 去重时两份分别落在 `data:` 与 `obj:` 两类 key 上，于是同一个 PPT 出现两次。现在按 **objectid → dataId → 目录键＋文件名＋大小** 三重归一，`saveCache()` 合并写与 `hydrateCache()` 走同一套逻辑，旧缓存也自动收敛。实测课件目录 40 行 → 26 行，同名重复组 13 组 → **0 组**。
- **随堂练习一次读全 + 去重**：新增 `scanActivities()` 直接调 `/v2/apis/active/student/activelist` 取 `activeType==42`，按 `status`/`endTime` 标「已结束 / 进行中」，不必先点开「任务」标签（实测 19 条）。同一场练习原本会出两行（`quiz:<id>` 与 `url:<答题页>` 两套 key），现在 `quizKeyOf()` 统一归到 activeId，合并保留带完整时间的名字，本课题目 38 → 21。
- **章节课件/视频归位到章节**：章节任务点里的课件常常在资料区也有一份，`sectionKey` 一条是 `ch:<knowledgeid>`、一条是 `dir:<dataId>`，旧逻辑「后扫到的覆盖先扫到的」会把章节归属冲掉——「1 总论」看着是空的，文件其实躲在 资料 / 课件。现在合并时章节优先，另一侧路径记 `alsoAt`，行内提示「同见 资料 / 课件」。实测 1 总论：课件 1（汽车构造01讲总论-2025.pptx，8.0 MB，`833ddfd40069e262fea170857372bc7c`）+ 视频 5 全部归到 `ch:1221971179`，直链 `https://d0.cldisk.com/download/833ddfd40069e262fea170857372bc7c` 长度 8402722 与列表一致。
- **换章自动补收**：新增 `collectPage()`，bootstrap、iframe 载入完成、URL 变化三处都会把当前页面并进列表（章节页换章只换中间 iframe、顶层 URL 往往不变，而 `autoScan()` 缓存新鲜时直接 return）。补到内容时页脚提示「已从当前页面补到 N 项」。
- **直链弹窗提速**：`resolveDoc()` 改为竞速——解析页先跑，后台中继只等 3 秒（原 8 秒），单个文件取链从约 40 秒降到几秒。
- **下载卡在「下载中 0%」/ 全部超时（重要修复）**：`resolveDoc()` 把预览框架的 `contentWindow` 交出去后，外层 `finally` 立刻 `remove()` 了那个 iframe，拿到的是**死窗口**，`requestBlob()` 的 `postMessage` 石沉大海，行状态永远停在「下载中 0%」，180 秒后报「下载超时」。现在新增 `openPreviewWorker()`，由 `runDocTask()` 自己开框架并持有到 blob 取回为止（`objectid` 直连；只有 `dataId` 时先换预览地址，并收第一个回报的 fileinfo）；框架路走不通时依次退回 `GM_xhr` 抓二进制 → 交浏览器下载器，`GM_xhr` 超时改为 600 秒，不再无声卡死。实测 `汽车构造02讲发动机总体构造.pptx`（`3a5a6f58c57762a1aa39b43ae3ffaee0`，5.9 MB）：解析地址 → 下载中 16% → 75% → 已完成约 2.4 秒，6174087 字节与列表一致；23.4 MB 的「第10讲 润滑系统（16:9）.pptx」并发下载同样跑完。
- **下载跑到一半改成直连、整份重下（重要修复）**：`requestBlob()` 原来用固定 20 秒**总超时**，几 MB 以上的文件传到一半就被判超时，掉到 `GM_xhr` 直连从头再下一遍，界面上就是「跑一半 → 改用直连接收」。现在超时分三层：`opts.first`（首段数据 180 秒，pan-yz 有时整份取完才一次性回报）、`opts.idle`（已有数据后 90 秒没新数据才算停滞，每收到一段进度就重新计时）、`opts.total`（1800 秒保险丝）；且框架路失败时会**重开一张新预览框架再试一次**（行状态显示「重开预览框架」），两次都不成才走直连。`GM_xhr` 也接了 `onprogress`，直连时有「直连 x / y」的百分比，不再是无声等待。实测《汽车传感与车载网络技术A》29 个 PDF 一次性全选下载：29/29 已完成，0 条落到直连、0 条重开框架、无残留 worker 框架。
- **健壮性**：`store.get()` 读到 `null`/`undefined` 回退默认值，缓存被写坏也不再让面板空白。
- 实测《汽车构造》全课：文档 59 · 视频 186 · 题目 21（19 场随堂练习 + 2 条章节测验）；资料区 157 文件全部可下载。

### 1.0.0.4（2026-11-19）

- **面板可自由拉伸**：八个方向把手 + 最小/最大约束，尺寸与位置持久化，双击角标复位。
- 修掉一个连带问题：展开面板时原来写死 `display: block`，会盖掉拉伸所需的 flex 列布局，现改为不写内联 display。
- 恢复记忆的位置/尺寸时按当前视口钳一次（换显示器或改窗口大小后，面板不会再有一半露在屏幕外），窗口 resize 时也会自动修正。
- 页脚右侧常驻当前版本号 `v1.0.0.4`，点击打开更新弹窗。

### 1.0.0.3（2026-11-19）

- **章节测验可导出**：章节里的「课前测验 / 课后练习 / 课内作业」不再被当作普通附件跳过。`iframe.ans-work-module` 的 `data` 里带 `workid`，据此请求 `/mooc-ans/api/work`（必须带 `ktoken`、该任务点的 `enc`、`courseid`，缺一个返回 403），302 到「已批阅」卷后整卷解析。
- **题型化答案解析**：单选映射成「D. 第二个黄金时代」、多选按 `A;B;C` 逐项展开、判断题取 `<i>错</i>`、填空题从 `.blankcon` 逐空取作答。
- **两级目录**：`posCatalog_title`（章）+ `posCatalog_name`（节）建树，保留「1.1」编号；旧版公选课不再是 26 条平铺。
- **递归扫 iframe**：学生学习页里测验嵌在 `cards → work 模块 → 题目页` 三层，原来只扫一层所以扫不到。
- **修 bug**：行内「下载 / 导出」按钮读的是建行时的状态快照，已完成的条目再点"重新下载"毫无反应。
- **修 bug**：底栏被「扫描完成」永久占用，下载队列进度完全看不见。
- **修 bug**：剪贴板被拒时只弹一句截断 40 字的链接，现改为弹出「下载直链」窗口，完整链接自动全选。
- **修 bug**：Word 导出静默降级为 Markdown（原因同上一节）。
- **更新检查**：版本号改读发布页脚本头的 `@version`，不必再同步维护 `notice.json`；并加降级护栏——发布版低于本机装过的最高版本时不提示更新。

## 开源协议

本项目基于 **GNU Affero General Public License v3.0** 发布，全文见 [LICENSE](LICENSE)。

请保留原有版权与许可声明。若修改后的程序支持用户通过网络远程交互，须按协议第 13 条向这些用户提供获取相应源代码的途径。

## 免责声明

仅用于**个人已选修课程**的资料备份与复习整理。请遵守学校规定与超星平台用户协议，未经授权，请勿传播或售卖课程资料。脚本本身的使用和分发遵循上述许可。
