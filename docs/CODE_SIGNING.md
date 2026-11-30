# 代码签名政策 / Code signing policy

Free code signing provided by [SignPath.io](https://about.signpath.io), certificate by [SignPath Foundation](https://signpath.org).

Windows 安装包由 SignPath Foundation 免费签名，证书颁发给 SignPath Foundation，所以安装时显示的发布者是「SignPath Foundation」。

## 签什么

只签名由本仓库源码在 GitHub Actions 上构建出的产物（工作流：[`.github/workflows/release-windows.yml`](../.github/workflows/release-windows.yml)）：

- `Doc Studio.exe`（应用主程序）
- `Doc Studio-Setup-<版本>-x64.exe`（安装包）

本地构建、手动上传的文件不会被签名。每次签名请求都需要下面的批准人在 SignPath 上手动批准。

## 团队角色 / Team roles

| 角色 | 成员 |
|---|---|
| 提交者与审核者（Committers and reviewers） | [cedcn](https://github.com/cedcn) |
| 批准人（Approvers） | [cedcn](https://github.com/cedcn) |

所有成员的 GitHub 和 SignPath 账号都开启了双重验证（MFA）。

## 隐私政策 / Privacy policy

This program will not transfer any information to other networked systems unless specifically requested by the user or the person installing or operating it.

Doc Studio 不收集遥测或使用统计。只有在用户使用相应功能时，才会连接下列服务：

| 服务 | 什么时候 | 发送什么 |
|---|---|---|
| Owlpin Gateway（`gateway.owlpin.cn`） | 用户登录云鸮小助账号、和 AI 对话时 | 账号登录信息；对话内容，以及 AI 为回答问题读取的文档内容 |
| WorkBuddy / 千问办公 | 用户登录对应订阅、用它和 AI 对话时 | 同上，发往对应服务商 |
| 更新服务器（腾讯云 COS） | 启动时和定期检查更新 | 不发送个人信息，只下载版本信息和安装包 |

文档、对话记录和登录信息都保存在本机。
