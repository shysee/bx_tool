# EPLAN PDF 转 Excel

Windows x64 工具，用于从文本型 EPLAN PDF 提取 BX 部件汇总表、IO 输入输出表和 MX 电气目录。统一界面也可以从 BX PDF 或 BX Excel 生成 PLM BOM。转换在本地完成。

## 使用

1. 在仓库的 Releases 下载并解压 `bx_tool-windows.zip`。
2. 双击 `EPLAN PDF 转 Excel.exe`，把 PDF 或包含 PDF 的文件夹拖入窗口，也可以用添加按钮选择文件。
3. 检查队列中的转换类型，选择输出目录，然后点 **开始转换**。将 BX Excel 加入队列时使用 **PLM BOM** 模式。需要在导出 BX 表时同时生成 BOM，可勾选 **BX 转换同步生成 PLM BOM**。
4. 独立工具支持把对应 PDF 拖到 EXE 图标上，也支持在 PowerShell 中传入 PDF 路径和可选的输出路径。程序完成后按回车退出。

```powershell
& '.\BX 转 Excel.exe' '.\example.pdf' '.\example.xlsx'
```

扫描件和布局差异较大的 PDF 可能无法正确识别。输出后可检查数据行、物料数量和 IO 点位。

## 构建

在 Windows 上安装带 Tkinter 的 64 位 Python 3.14，然后在项目根目录执行。

```powershell
py -3.14 -m pip install -r requirements-build.txt
py -3.14 eplan_converter_gui.py

$specs = 'EPLAN PDF 转 Excel.spec', 'BX 转 Excel.spec', 'IO 转 Excel.spec', 'MX 转 Excel.spec'
foreach ($spec in $specs) {
    py -3.14 -m PyInstaller --noconfirm --distpath dist --workpath build $spec
    if ($LASTEXITCODE -ne 0) { throw "Build failed: $spec" }
}
```

`启动转换界面.bat` 可启动源码版。`打包为EXE.bat` 单独构建统一 GUI，产物位于 `转换工具`。

## 发布

将首行严格为 `Release vN.N.N` 的提交推送到 `main`，例如 `Release v0.1.0`。Windows Actions 构建四个 EXE 并运行 smoke test，随后创建指向该提交的 Release，上传 `bx_tool-windows.zip` 和 `bx_tool-windows.zip.sha256`。每次发布使用新的版本号。

可在 PowerShell 中计算下载包的 SHA256，并与随 Release 提供的校验值比对。

```powershell
Get-FileHash -Algorithm SHA256 -LiteralPath '.\bx_tool-windows.zip'
```
