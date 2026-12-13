# WordAsk

**选中 Word 里的问题，按 `Ctrl + Alt + J`，让 Codex 把回答写在原文下方。**

WordAsk 是用 **C# / Windows Forms** 编写的 Windows 托盘助手。它通过 Word COM 接口读写正文，在后台启动本机的 [Codex App Server](https://developers.openai.com/codex/app-server/)。日常使用无需切换终端、打开聊天网页或启用 Office 宏。

可以用它润色段落、翻译、接着上一轮追问，也可以让 Codex 读取项目资料、比较文档或生成新文件。其他支持 Windows UI Automation 的编辑器可通过选区和剪贴板使用部分功能。

## 第一次使用

### 准备运行环境

| 组件 | 要求 |
| --- | --- |
| 系统 | 64 位 Windows，建议 Windows 10 / 11 x64，安装 .NET Framework 4.8 或 4.8.1 |
| Word | 可正常打开和编辑文档的 Microsoft Word 桌面版。网页版无法使用 COM 自动写回 |
| Codex | 已安装并登录的 [Codex CLI](https://developers.openai.com/codex/cli/)，支持 `codex app-server --stdio`。项目开发时使用 0.175.0 |
| 账户与网络 | 可用的 Codex 访问权限、相应额度和网络连接。使用本机已有登录，程序不附带账号或密钥 |

如果已装好 Codex，可直接运行下面最后两条命令检查环境。使用 npm 安装时先安装 [Node.js LTS](https://nodejs.org/)。

```powershell
npm.cmd install -g @openai/codex
codex.cmd login
codex.cmd login status
codex.cmd app-server --help
```

通过其他方式安装时，请让 `codex.exe` 位于系统的 `PATH` 中，并使用 `codex login` 登录。WordAsk 会优先查找当前用户 npm 全局安装目录中的原生程序。具体登录方式见 [Codex 身份验证](https://developers.openai.com/codex/auth/)。

### 启动并试用

1. 从 [Releases](https://github.com/mab528873-dev/WordAsk/releases/latest) 下载 Windows x64 压缩包，解压后双击 `WordAsk.exe`。也可以按下文从源码编译。
2. 在系统托盘中找到蓝底白色 **W**。右键菜单可设置模型、推理强度、输出速度、联网搜索和提示。普通通知默认静默。
3. 在 Word 可编辑正文中输入下面两行，一起选中并按 **Ctrl + Alt + J**。

   > 请把下面这句话改得更简洁，保留日期和时间。
   >
   > 我们将于 6 月 12 日下午 3 点召开一次关于项目进度的会议。

4. 保留选区并让 Word 留在前台。回答会插在选区下方。另起一行输入“再改成正式通知”，只选中这句，按 **Ctrl + Alt + K** 追问。

如果等待时切换了窗口或改变了选区，助手会跳过自动插入。按 **Ctrl + Alt + L** 复制最近的成功答复，再选择粘贴位置。

## 快捷键

| 按键 | 操作 |
| --- | --- |
| `Ctrl + Alt + J` 或 `Ctrl + Alt + U` | 发送选区，开始新的 Codex 会话 |
| `Ctrl + Alt + K` | 在同一文档窗口中接着追问 |
| `Ctrl + Alt + B` | 发送当前剪贴板文字，开始新会话 |
| `Ctrl + Alt + L` | 复制最近的成功答复 |
| `Ctrl + Alt + Y` / `Ctrl + Alt + N` | 授权面板出现时批准或拒绝，也可直接点击按钮 |
| `Ctrl + Z` | 撤销 Word 中的文字插入，不会撤销磁盘操作 |

## 文件操作与隐私

建议先把 Word 文档保存在专用项目文件夹里，再发起文件任务。例如选中以下要求。

> 读取当前文件夹里的两份报告，按主题列出结论和分歧。新建一份“对比结果.docx”，不要覆盖原件。完成后请检查文件并返回实际路径。

- **工作目录**通常是已保存的本地 Word 文档所在目录。未保存的文档及其他编辑器默认使用 Windows“文档”下的 `WordAsk 工作区`。Codex 在工作区内可直接创建、修改和删除文件，重要材料请先备份。
- **桌面导出**默认开启。专用导出工具可在桌面或已有子目录新建常用格式的文件，重名时自动编号。此保护只适用于该导出工具。其他工作区外的写入可能需要额外批准。
- **审批**会显示申请原因及操作详情。确认路径和命令后再批准。切回原窗口可继续处理，超时 5 分钟默认拒绝。静默模式也会显示审批请求。
- **数据处理**使用在线模型。选区、主动提交的剪贴板文字和任务中读取的材料可能发送给模型，Codex 可按本机配置保留会话历史。关闭网页搜索不会让模型离线运行。

更多设置、权限边界和故障排查见 [使用说明](使用说明.md)。

## 从源码构建

在 Windows x64 上下载并解压源码，在包含 `build.ps1` 的文件夹打开 PowerShell。如果已有同目录的 WordAsk 在运行，请先从托盘退出。

```powershell
.\build.ps1
.\Check.exe offline
.\WordAsk.exe
```

构建脚本使用 .NET Framework 自带的 64 位 C# 编译器，生成 `WordAsk.exe` 和测试程序 `Check.exe`。日常运行无需测试程序、Visual Studio 或 Python。处理特定文件时 Codex 可能还需要相应工具。

| 检查命令 | 覆盖范围 |
| --- | --- |
| `Check.exe offline` | 离线检查授权文案、导出和同名保护 |
| `Check.exe simulated` | 用模拟窗口检查授权面板和两个决策按钮 |
| `Check.exe word` | 用独立隐藏的 Word 实例检查选区、授权和插入 |
| `Check.exe online` | 调用真实 Codex 测试文件处理、追问和搜索，消耗账户额度 |

## 作者

- **[mab528873-dev](https://github.com/mab528873-dev)** · 项目发起、需求设计与实际使用反馈
- **OpenAI Codex** · 协作开发、测试与文档整理

WordAsk 是独立项目，未由 Microsoft 或 OpenAI 官方发布。
