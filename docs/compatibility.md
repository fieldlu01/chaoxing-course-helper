# 兼容性与验证记录 · 1.1.0.4

2026-12-18 · [使用指南](../README.md) · [更新日志](../CHANGELOG.md)

## 答题框回填

对照 [SamBUFF 选择题处理](https://github.com/SamBUFF/chaoxing-course-helper/blob/main/scripts/chaoxing.mjs) 和 [YearEnd1 的控件适配](https://github.com/YearEnd1/XueXiTong-Ai-Assistant/blob/HEAD/src/content/filler.js)，按题干及选项文字匹配，触发页面点击或输入事件。仅覆盖已识别的控件。编辑器内部同步、逐题翻页、学校定制模板及真实草稿保存仍需实测。

## 未作答页面

| 来源 | 读取路径 | 验证重点 |
|---|---|---|
| [SamBUFF 作业页](https://github.com/SamBUFF/chaoxing-course-helper/blob/HEAD/scripts/chaoxing.mjs) | 作业入口保留 task 地址。编辑页从 questionLi、qtContent、answerBg 读取题干和选项。 | 未提交时不依赖批阅记录，批阅页照常读取。 |
| [编辑页选项解析](https://github.com/chenhuilin2/chaoxing-work-export/blob/HEAD/src/extractors/option-parser.ts) | 优先读原有选项容器，缺失时识别 radio、checkbox、option 语义和 addChoice 标记。 | 未勾选时保留全部选项，已勾选时区分个人作答。 |
| [随堂练习与移动端结构](https://github.com/strawberry-little-bear/auto-chaoxing/blob/HEAD/app/chaoxing.py) | 进行中优先读取 quizDetail2，已结束优先读取 getAnswerResult。兼容 questionlist 和 questionList。 | 区分选项数组与标答。只读取开放内容，不调用提交接口。 |
| 本脚本的页面补收 | 页面、框架或动态加载的题目可进入列表。当前页内容优先于旧的作答快照。 | 验证空白卷、部分作答、取消选择、单题与批量筛选、Word 字段隔离。 |

## GitHub 参考与实现

参考公开实现中的页面结构、字段和交互行为，在原脚本中适配。保留 AGPL-3.0。下列链接用于追溯设计依据，未把外部助手作为运行依赖。

| 功能 | GitHub 参考 | 本地处理 |
|---|---|---|
| 新旧课程目录 | [erya-helper](https://github.com/0x5457/erya-helper/blob/HEAD/src/injection/inject.js)、[chaoxing-course-helper](https://github.com/SamBUFF/chaoxing-course-helper/blob/HEAD/scripts/chaoxing.mjs) | 区分 getTeacherAjax 和 toOld 的章节参数，兼容字符串与数字，按章节及小节命名。 |
| 章节附件、嵌套页面、整目录操作 | [chaoxing-downloader](https://github.com/Wxc-creator/chaoxing-downloader/blob/HEAD/chaoxing-downloader.user.js) | 页面与框架补收，识别多卡片，按真实附件 ID 去重，递归收集搜索范围内的子目录。 |
| 资料目录和原件下载 | [xuexitong-cli](https://github.com/DanMo661/xuexitong-cli/blob/HEAD/xuexitong_mcp/client.py)、[mini-hbut](https://github.com/superdaobo/mini-hbut/blob/HEAD/docs/chaoxing-protocol.md) | folder、afolder 和带独立 enc 的子目录。预览失败后，有资料 ID 可请求课程的 downloadData。 |
| 文档预览、复制直链 | [FusionEdition](https://github.com/KenXK/ChaoxingDownload_FusionEdition)、[lcandy2](https://github.com/lcandy2/user.js/tree/HEAD/websites/chaoxing.com/chaoxing-downloader)、[clipboard.js](https://github.com/zenorocha/clipboard.js/blob/HEAD/src/actions/copy.js) | 每个下载任务对应自己的预览窗口。支持预览页解析、二进制下载、剪贴板失败时手动复制。 |
| 视频与音频 | [mediago](https://github.com/Sophomoresty/mediago/blob/HEAD/internal/extractor/chaoxing/resources.go)、[FusionEdition](https://github.com/KenXK/ChaoxingDownload_FusionEdition) | 读取 download、httphd、http、httpmd 等可用直链。保留音频扩展名，播放列表不当作 MP4 保存。 |
| 下载进度与文件保存 | [three.js FileLoader](https://github.com/mrdoob/three.js/blob/HEAD/src/loaders/FileLoader.js)、[FileSaver.js](https://github.com/eligrey/FileSaver.js/blob/HEAD/src/FileSaver.js) | 按实际字节上报，校验 Content-Range 起止与长度，拒绝空文件、常见错误页与不完整响应。 |
| 批量、暂停、取消、重试 | [p-queue](https://github.com/sindresorhus/p-queue/blob/HEAD/source/index.ts)、[p-retry](https://github.com/sindresorhus/p-retry/blob/HEAD/index.js) | 两个并发槽，取消只影响等待项，保留加入队列时的导出设置，失败可重试。 |
| 章节测验、作业、考试 | [chaoxing-question-exporter](https://github.com/suyu-ops/chaoxing-question-exporter)、[ChapterTest Extractor](https://github.com/Dysnyma/Chaoxing-ChapterTest-Extractor)、[作业解析](https://github.com/SamBUFF/chaoxing-course-helper/blob/HEAD/scripts/chaoxing.mjs) | 兼容 TiMu、questionLi、mark_item、Zy_ulTop、answerBg、mark_letter、answerList 等结构。 |
| 个人答案、标准答案与解析 | [common-answer.ts](https://github.com/chenhuilin2/chaoxing-work-export/blob/HEAD/src/extractors/common-answer.ts)、[text.ts](https://github.com/chenhuilin2/chaoxing-work-export/blob/HEAD/src/utils/text.ts) | 区分个人区与标准区，处理同级空标题、按空编号、未答项及解析容器。保留明确的空作答。 |
| 随堂练习 | [Icarus](https://github.com/OpenBond-Project/Icarus/blob/HEAD/xxt_get/quick_check.py)、[auto-chaoxing](https://github.com/strawberry-little-bear/auto-chaoxing/blob/HEAD/app/chaoxing.py) | 识别活动类型 42、结果列表、personAnswer.myoption 与旧版 answer 选项数组。 |
| Word 与 Markdown | [docx Packer](https://github.com/dolanmiu/docx/blob/HEAD/src/export/packer/packer.ts)、[学习通题目导出](https://github.com/suyu-ops/chaoxing-question-exporter) | 两种格式共用字段选择。读取不到题目时提示失败，避免输出空卷。 |
| AI 配置与答题 | [AI 接口适配](https://github.com/YearEnd1/XueXiTong-Ai-Assistant/blob/HEAD/src/background/adapters.js)、[学习通助手配置](https://github.com/Regionnor/xue-xi-tong)、[学习通题目导出](https://github.com/suyu-ops/chaoxing-question-exporter)、[模拟上游](https://github.com/QGYB/xuexitong-ai-helper) | 自填地址、模型和密钥，测试连接、单题、整卷、停止、单独导出。自定义地址需 @connect *。用户确认后可将答案写入草稿，解析独立显示。 |
| 搜索、排序、折叠和公告 | [目录树](https://github.com/Wxc-creator/chaoxing-downloader)、[ARIA Treeview](https://github.com/w3c/aria-practices/blob/HEAD/content/patterns/treeview/examples/js/treeview-navigation.js) | 目录或名称视图，按筛选结果全选，公告支持展开收起。 |
| 拖动和八向缩放 | [jQuery UI draggable](https://github.com/jquery/jquery-ui/blob/HEAD/ui/widgets/draggable.js)、[resizable](https://github.com/jquery/jquery-ui/blob/HEAD/ui/widgets/resizable.js) | 缩放并保存位置，收起再展开与双击重置时校正越界位置。 |
| 缓存与版本检查 | [quick-lru](https://github.com/sindresorhus/quick-lru/blob/HEAD/index.js)、[Violentmonkey 更新逻辑](https://github.com/violentmonkey/violentmonkey/blob/HEAD/src/background/utils/update.js)、[compare-versions](https://github.com/omichelsen/compare-versions/blob/HEAD/src/compareVersions.ts) | 课程、班级与可取得的学习者标识组成缓存键，缺少 cpi 时不保存整卷作答。检查更新失败时清除旧结果。 |

## 可复现检查

在项目根目录运行。使用 Edge、Node.js、playwright-core 1.66.0、docx 7.1.0 和 jszip 3.10.2。测试使用模拟页面与响应，不要求账号或密钥。

```sh
npm install --no-save --package-lock=false playwright-core@1.66.0 docx@7.1.0 jszip@3.10.2
node --check chaoxing-course-downloader.user.js
node tests/regression.cjs
node tests/bootstrap.cjs
node tests/ai.cjs
node tests/fill.cjs
node tests/downloads.cjs
node tests/comparison.cjs 4c50dcd
```

历史对比需本地存在 61ee61f。仅检查当前文件时可以省略该参数。

| 命令 | 验证内容 |
|---|---|
| node tests/comparison.cjs 4c50dcd | 同一组 100 项样例。1.1.0.3 与 1.1.0.4 均通过 100 项。含 Word、Markdown 各 15 种非空字段组合。新增样例针对已知缺陷，数字不表示真实课程成功率。 |
| node tests/bootstrap.cjs | 加载完整脚本，登录页退出、跨框架收题、动态资源、空白题目变更、路由变化，四种窗口宽度下的三个标签页。 |
| node tests/regression.cjs | 公告、选择、搜索、随堂练习、章节题目、Word 内部 XML、Markdown 和依赖不可用时的回退。 |
| node tests/downloads.cjs | 29 项下载与兼容性检查。两个预览窗口逆序响应，Edge 接收 PDF、PPTX、MP3、MP4、DOCX 五个合成字节样本。另核对跨 4 MiB 分界的视频拼接、空包、错位、未授权及批阅分区。 |
| node tests/fill.cjs | Edge 开启默认弹窗拦截，等待用户激活失效后点击确认。27 项检查涵盖跨页回填、取消、多空、选项换序、模拟 UEditor 同步及隐藏草稿保护。模型与课程均为本地模拟。 |
| node tests/ai.cjs | 37 项模拟检查。地址、密钥存储、取消、连接错误、输出隔离、断点继续与导出。 |
| node tests/quiz.cjs | 50 项模拟检查，涵盖数字选项、判断题、延迟选中、补空及异常返回。13 题模拟卷仅请求 5 道空题，再次运行不重复请求。 |

## 边界

- 未作答筛选以实际读到的作答为准。隐藏答案、分屏分页、富文本输入或题序变化可能导致识别不完整。
- 已只读核对随堂练习 answerQuestion2 页的题干、选项、输入框和答题卡。未在真实课程中写入或提交答案。课程模板按已知结构识别，无法据此承诺所有历史版本、学校定制页面、手机端或后续改版可用。资料区沿用最多 40 个目录，章节沿用首张加最多 8 张后续卡片，同源页面向下扫描 4 层。
- 下载样本用于校验传输、命名与内容一致性，未用真实大文件、加密流或浏览器下载管理器验证。浏览器接管后需在下载列表确认结果。平台登录、权限、验证码和有效期要求仍然适用。
- 未调用真实 AI 服务。模型仅处理文字，依赖图片、公式和上下文的试题需人工复核。关闭对话框会丢弃未导出的建议。接口服务方会收到题干和选项，使用前请核对其中是否含个人信息。
