# 安全与隐私

## 数据边界

- 本项目是本地 Windows UI Automation 脚本，不包含网站 HTTP API 调用。
- 脚本不读取或保存账号密码、Cookie、学号、手机号或浏览器登录数据；登录由用户在浏览器中手动完成。
- 脚本会读取当前浏览器页面上的教材书名、书号、评价表单控件类型、屏幕位置和提示文字，用于填写与校验。
- 运行时生成的以下文件属于本地数据，已在 `.gitignore` 中排除：
  - `logs/eval_v2_*.log`：教材名称、书号、识别结果、提交结果；
  - `logs/ui_*.txt`：UI Automation 控件树快照，可能包含页面可见文字；
  - `teacher_scores.csv`：真实评分表；
  - `teacher_scores.local.csv` 等本地覆盖文件。

## 分享与上报

不要在公开 Issue、截图或仓库中发布真实评分表、含个人信息的日志或未脱敏的 UI 快照。脱敏方法见 [docs/TROUBLESHOOTING.md](docs/TROUBLESHOOTING.md#11-如何安全地分享日志或诊断快照)。

若发现脚本可能泄露数据或存在其他安全问题，请优先通过 GitHub 仓库的 **Security → Report a vulnerability** 私下联系维护者。没有该入口时，可提交只包含最小复现步骤的 Issue，不附带任何真实账号、日志原文或评分数据。

## 支持范围

仅对当前主分支的 `v2.2` 提供安全更新。`v2.0`、`v2.1` 与 `legacy/v1.0` 仅保留作历史参考。
