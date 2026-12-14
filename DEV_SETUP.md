# DEV_SETUP: OutlookQuickMove 开发环境

## Outlook 版本

当前确认版本：

`Microsoft Outlook for Microsoft 365 MSO (Version 2605 Build 16.0.20026.20076) 64-bit`

该版本可走经典 Outlook VSTO 插件开发路线。

## Visual Studio 安装

安装 Visual Studio 2022 Community / Professional / Enterprise。

工作负载选择：

`Office/SharePoint development`

建议保留：

- Office Developer Tools for Visual Studio
- Visual Studio Tools for Office (VSTO)
- .NET Framework 4.8 development tools
- .NET Framework 4.7.2 development tools
- IntelliCode

可以不装：

- Web Deploy
- GitHub Copilot
- .NET Framework 4.6.2-4.7.1 development tools
- .NET Framework 4.8.1 development tools
- Windows Identity Foundation 3.5

## 创建项目

1. 打开 Visual Studio 2022。
2. 选择 `Create a new project`。
3. 搜索 `Outlook VSTO Add-in`。
4. 选择 `Outlook VSTO Add-in`，不要选择 `Outlook Web Add-in`。
5. Language 选择 `C#`。
6. Framework 选择 `.NET Framework 4.8`。
7. Project name 建议 `OutlookQuickMove`。
8. 不勾选 `Place solution and project in the same directory`。

推荐目录结构：

```text
OutlookQuickMove/
  OutlookQuickMove.sln
  OutlookQuickMove/
    OutlookQuickMove.csproj
    ThisAddIn.cs
```

## 首次验证

创建后按 `F5`。

期望结果：

- Visual Studio 启动 Outlook。
- Outlook 正常打开。
- 没有 VSTO 加载错误。

检查插件：

`File` -> `Options` -> `Add-ins`

确认插件出现在 Add-ins 列表中。

## 添加 Ribbon

1. 右键项目。
2. `Add` -> `New Item`。
3. 搜索 `Ribbon`。
4. 选择 `Ribbon (Visual Designer)`。
5. 命名为 `QuickMoveRibbon.cs`。
6. 添加 Group。
7. 添加 Button。
8. Button 文本设为 `Quick Move`。
9. 点击事件中先写测试弹窗。

测试代码：

```csharp
private void buttonQuickMove_Click(object sender, RibbonControlEventArgs e)
{
    System.Windows.Forms.MessageBox.Show("Quick Move triggered.");
}
```

再次 `F5`，确认 Outlook 中能看到按钮并成功弹窗。

## 添加 WinForms 对话框

新增 Windows Form：

`MoveToFolderForm.cs`

建议控件：

- `TextBox` named `textSearch`
- `ListBox` named `listFolders`
- `CheckBox` named `checkMarkAsRead`
- `Button` named `buttonOk`
- `Button` named `buttonCancel`

建议属性：

- `AcceptButton = buttonOk`
- `CancelButton = buttonCancel`
- `StartPosition = CenterParent`

Form 打开后：

```csharp
textSearch.Focus();
```

## 发布部署

开发调试阶段：

- 使用 F5 调试。

个人使用阶段：

- 可先用 ClickOnce。

企业稳定使用：

- 建议使用 MSI / WiX。
- 建议使用代码签名证书。
- 确认目标电脑已安装 VSTO Runtime。

## 自动发布

在 `main` 完成代码审查后，将新的四段式版本标签推送到同一提交。版本号必须高于最新发布版，例如 `v1.0.1.6`。使用维护者的 Git 身份推送标签，发布完成前保持 main 不变。

- [构建工作流](.github/workflows/release.yml)验证标签并编译 Release DLL。
- [发布工作流](.github/workflows/publish.yml)在构建成功后，从默认分支重新核对标签和提交。只有 main 可使用 `release-signing` 环境。签名作业在临时 Windows runner 上生成安装包并校验，只有安装包交给发布作业。发布作业复核标签、提交及附件 SHA-256，创建草稿并发布。请勿把签名材料写入仓库、日志或缓存。
- 在 Actions 手动选择 main 运行构建工作流，可以用正式证书验证完整打包流程。该检查使用演练版本号，跳过附件上传和对外发布。
- 已有同名标签或草稿时请先检查记录，不要移动标签或覆盖附件。

## 备用手工发布流程

1. 审查公开源码、提交身份及截图，为确认的提交创建新的 `vX.Y.Z.W` 标签并推送。不要移动已有标签。
2. 在 Actions 选择 [Build and draft release](.github/workflows/release.yml)，从该标签运行。Windows 构建通过后，工作流会为该标签创建草稿。选择 main 运行时会触发上述签名检查。
3. 在隔离的 Windows 签名环境检出同一标签，用 VS 2022 MSBuild 的 Publish 目标构建 Release。将 `ApplicationVersion` 设为去掉 v 的四段版本号，仅为这次发布启用签名。保持 Release 调试符号关闭。签名密钥和本地配置不得上传。
4. 在签名机独立验证安装程序和两份 ClickOnce 清单的签名、发布者、版本及文件哈希。检查安装包没有个人信息、调试路径或密钥。把 `setup.exe`、顶层 `OutlookQuickMove.vsto` 以及只含本次版本的 `Application Files` 目录打包为 `OutlookQuickMove-X.Y.Z.W.7z`。用 `Get-FileHash` 计算本机压缩包的 SHA-256。
5. 将该附件上传到草稿，在发行说明中列出 SHA-256。核对后从 **main** 手动运行 [Verify and publish ClickOnce](.github/workflows/publish.yml)。默认模式 `rehearse` 使用一次性证书演练打包，不发布。正式发布时选择 `publish-draft`，输入标签和签名机计算的 SHA-256。校验通过即公开发布。发布后再次核对下载文件的摘要。
