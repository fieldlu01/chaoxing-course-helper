# 项目参考资料

## 借鉴与差异

同类开源脚本可参考：

- [Fiatnorm/Chaoxing-PDF-Dumper](https://github.com/Fiatnorm/Chaoxing-PDF-Dumper)：章节批量扫描、按章节勾选、复制接口 JSON
- [hzb666/ChaoXingDownload](https://github.com/hzb666/ChaoXingDownload)：ppt/doc/pdf/mp4/flv/mp3/avi 多类型支持
- [RytterMohn/chaoxingDownload](https://github.com/RytterMohn/chaoxingDownload)：XHR 下载 + 进度条、从 `fn=` 取真实文件名
- [gandizm/ChaoXingDownload](https://github.com/gandizm/ChaoXingDownload)：章节内不可下载资料的取流思路

[当前版本功能对照及测试记录](compatibility.md)

## 跨页回填与编辑器

- [MDN 的 window.open 说明](https://github.com/mdn/content/blob/main/files/en-us/web/api/window/open/index.md)记录浏览器对用户交互的要求。脚本在确认按钮的点击事件中直接打开新页。
- [SamBUFF 的章节练习实现](https://github.com/SamBUFF/chaoxing-course-helper/blob/main/scripts/quizcard.mjs)展示了 UEditor 与隐藏答题字段的关联。本项目只同步匹配的编辑器，字段归属不明确时提示人工核对。
