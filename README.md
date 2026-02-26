# ExcelSplitWin7

Win7 可运行的 Excel 拆分工具（`.exe`），功能：
- 选择 `.xlsx`
- 选择工作表
- 选择拆分列
- 按该列值拆分生成多个 `.xlsx`
- 文件名格式：`字段名_值.xlsx`
- 输出目录：源文件同目录

## 开发环境
- Windows 7/10/11
- Visual Studio 2019 或 2022
- .NET Framework 4.8

## 打开与编译
1. 打开 `ExcelSplitWin7.sln`
2. 选择 `Release | Any CPU`
3. Build Solution

生成的 exe：
- `ExcelSplitWin7/ExcelSplitWin7/bin/Release/ExcelSplitWin7.exe`

## 兼容性说明
- 项目不依赖第三方 NuGet 包，避免 Win7 额外运行时问题。
- 仅支持 `.xlsx`（不支持老格式 `.xls`）。

## GitHub Actions 自动构建 EXE
仓库已包含工作流：`.github/workflows/build-excelsplit-win7.yml`

使用方式：
1. 把仓库推到 GitHub。
2. 打开 `Actions` -> `Build ExcelSplitWin7`。
3. 点击 `Run workflow`。
4. 构建完成后在该次运行页面下载 Artifact：`ExcelSplitWin7-Release`。

Artifact 里包含：
- `ExcelSplitWin7.exe`
- 运行所需 `.dll`（如有）
