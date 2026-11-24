# 超星学习通课程资源助手

> 超星学习通（Chaoxing / 泛雅）课程资源扫描与下载油猴脚本。自动读取整门课程的文档、教学视频与作业/考试/随堂练习，按课程目录树分组，一键下载或导出。

[![License: GPL-3.0](https://img.shields.io/badge/license-GPL--3.0-blue.svg)](LICENSE)
[![Version](https://img.shields.io/badge/version-1.0.0.6-green.svg)]()
![Platform](https://img.shields.io/badge/platform-Tampermonkey%20%7C%20ScriptCat-orange)

- 仓库地址：<https://gitee.com/fieldlu/chaoxing-course-helper>
- 脚本图标：学习通官方 icon（`http://pan-yz.chaoxing.com/favicon.ico`）
- 脚本文件：`chaoxing-course-downloader.user.js`

# 超星课程资源助手 · 使用说明

一个 Tampermonkey 用户脚本，在超星学习通课程页面右下角挂一个资源面板，自动汇总课程里的**文档、视频、作业与考试**，并支持下载/导出。

## 安装

1. 浏览器已装 Tampermonkey（油猴）。
2. 打开油猴面板 →「添加新脚本」→ 清空模板 → 粘贴 `chaoxing-course-downloader.user.js` 全文 → `Ctrl+S` 保存。
3. 首次运行若弹出跨域请求授权（`chaoxing.com`、`cldisk.com`），选择「总是允许」。

## 使用

打开任意课程页面（章节学习页 `studentstudy`、课程主页 `mycourse/stu`、资料页都可以），右下角出现「课程资源」面板。

- **自动扫描**：进入课程页即自动读取整门课程（章节树 → 每章课件 → 资料区递归 → 作业 → 考试 → 随堂练习），无需手动点。结果缓存 6 小时，页内切换（章节/资料/作业/任务）也会自动补扫；缓存未过期时秒开，点右上「扫描」可强制刷新。
- **文档**：按 PDF / PPT / Word / 表格 筛选，单个下载或勾选后批量下载；下载中显示百分比与进度条。
- **视频**：列出教学视频（含时长、大小），点击下载交给浏览器；大文件建议用「复制链接」丢给 IDM / Motrix / aria2。
- **题目**：章节测验 / 作业 / 考试 / 随堂练习都可整卷导出为 **.docx**（题干＋选项＋标准答案＋我的作答＋解析），导出字段可在「题目」页自由组合。

面板可**拖动**、**八向拉伸**、可收起，尺寸/位置/选中标签都会记住。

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
- 页脚右侧常驻当前版本号（如 `v1.0.0.5`），点一下直接打开更新弹窗

> 实现参照 jQuery UI `resizable` 的八向 `handles` + `dx/dy` + `_respectSize` 约束模型（拖动西/北边时同步位移，触到最小尺寸把对侧钉住），没有引入依赖。

## 排序与分组（目录树）

- **位置**（默认）：按课程原始结构做目录树，一级 / 二级 / 三级逐层缩进，编号 `01` → `01.1` → `01.1.1`。
  - 章节：`01 概述` → `01.1 发展背景` → 课件
  - 资料：`01 资料` → `01.2 实习` → `01.2.1 实验_蓝牙通讯` → 文件
  - 章节测验：`1 改革开放拉开大幕` 下的 `课前测验1` / `课后练习1`
  - 题目：`作业` / `考试` / `随堂练习`
- **名称**：点工具栏「位置」切换为按文件名平铺排序。
- 每一层标题都可点击折叠/展开，标题栏吸顶，右侧数字是该层含子层后的总条目数；底部「全折叠 / 全展开」一键处理。

## 导出为 Word（DOCX）

题目（作业 / 考试 / 随堂练习）默认导出 **.docx**，用与小雅辅助工具相同的 `docx@7.1.0` 库（`@require` 自动加载），直接由结构化题目生成 OOXML，不经过 Markdown 中转：

- 标题 + 类型/状态/题量元信息
- 每题：题号 + 题型 + 分值（加粗小标题）、题干、选项、标准答案（绿）、我的作答（蓝）、解析（灰）
- 正文字体宋体 11pt，可直接在 Word / WPS 里继续编辑

`docx` 库按 **裸标识符 → `window` → `unsafeWindow` → `globalThis`** 依次查找（部分脚本管理器的 `@require` 只注入沙箱作用域，`window.docx` 取不到），全都没有时再依次从 `cdn.jsdmirror.com` → `cdn.jsdelivr.net` → `unpkg.com` 现拉一次并缓存。三者全失败才退回导出 Markdown，并在状态栏写明原因。

## 导出字段自由组合

题目页的筛选行变成四个开关：**题目 / 标准答案 / 我的作答 / 解析**。想只要题干就关掉后三个，想对答案就只留「标准答案」，选择会记住。导出文件头会注明本次包含的字段。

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
- **直链**：每行「链」按钮解析并复制签名直链，便于丢给 IDM / aria2。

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

> 浏览器若拦截程序化下载（Edge 默认「询问下载位置」），文件不会落地但面板仍会显示已完成，此时请点该行「链」复制直链，或把 Edge 下载设置改为「自动保存到默认目录」。

## 已知限制

- 视频清晰度只有平台转码的那一档（多为 `sd.mp4`），原片走 `download` 接口；该接口给的是 `http://`，脚本会自动升级为 `https://`，否则会被混合内容策略拦截导致下载失败。
- 考试导出依赖 `reVersionPaperMarkContentNew` 接口，个别学校若关闭成绩详情，会退化为只导出成绩页信息。
- 视频体积大（本课单集 ≈188 MB），批量下载请自行控制节奏。
- 机构 id（`k=` 参数）默认按 `1730`，个别学校不同，可在脚本 `videoInfo()` 里改。


## 更新记录

### 1.0.0.6（2026-11-24）

- **资料区（课程文件）补全**：新增 `scanDataArea()`，从「资料」页的 `stu-datalist` 起步逐层遍历目录树（`afolder` 递归），教师课件、参考教材、课件、慕课视频等目录一起扫；文件名统一 `decodeName()` 解码。实测《汽车构造》资料区 157 个文件全部读到（pdf 21 / pptx 25 / mp4 103 / 其余 8）。
- **视频格式扩展**：`VIDEO_EXT` 从 5 种扩到 18 种（mp4/flv/avi/mov/wmv/mkv/m4v/mpg/mpeg/m2ts/ts/rmvb/rm/3gp/asf/f4v/ogv/webm）外加常见音频；图书/期刊类型只要有 `objectid` 也收录。
- **随堂练习一次读全**：新增 `scanActivities()`，直接调 `/v2/apis/active/student/activelist` 取 `activeType==42` 的随堂练习，按 `status`/`endTime` 标「已结束 / 进行中」。原来要先手动点开「任务」标签让 iframe 加载才有条目。实测本课 19 条。
- **直链弹窗提速**：`resolveDoc()` 改为竞速——解析页先跑，后台中继只等 3 秒（原 8 秒），单个文件取链从约 40 秒降到几秒。
- 资料区首层读空时自动换鉴权组合再试（`stuenc` / `enc` / 裸参）。
- 实测《汽车构造》全课：文档 73 · 视频 217 · 题目 20（含随堂练习 19）。

### 1.0.0.5（2026-11-24）

- **章节资源漏抓修复（重要）**：一章的内容不止一张卡片——课件、视频经常分开存在不同卡片里，接口靠 `num` 区分。旧代码只请求 `num=0`，所以每章只拿到第一张（通常是 PPT），后面的视频整页丢失。现在逐张往后取（`num=0..N`），遇到空页或内容重复的页才停，最多 8 张。
- 实测《汽车构造》（`courseid=266147472`）：视频 **5 → 106**，文档 27，题目 1；106 个视频按 6 个章正确归组，直链照旧走 `/ananas/status/<objectid>`。
- 新增 `countCardItems()`（数单页可识别附件）、`cardSig()`（页面签名，防重复页）、`collectCardPages()`（逐页抓取）；`fetchCards()` 返回的缓存记录里多一个 `pages` 数组，扫描与测验导出共用。
- 页脚版本号更新为 `v1.0.0.5`。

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

本项目基于 **GNU General Public License v3.0** 发布，全文见 [LICENSE](LICENSE)。

你可以自由使用、修改、分发，但衍生作品必须以同样的 GPL-3.0 协议开源，并保留原作者署名。

## 免责声明

仅用于**个人已选修课程**的资料备份与复习整理。请遵守学校规定与超星平台用户协议，不要用于传播、售卖或任何商业用途。
