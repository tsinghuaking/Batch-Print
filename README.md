简体中文 | [English](README_en.md)

<div align="center">
  <img src="docs/logo.png" alt="Batch Print Tool" width="260">
</div>

<div align="center">

![License](https://img.shields.io/badge/License-MIT-green.svg)
![Python](https://img.shields.io/badge/Python-3.8%2B-blue.svg)
![OS](https://img.shields.io/badge/OS-Windows-blue.svg)
[![Release](https://img.shields.io/github/v/release/tsinghuaking/Batch-Print?label=Release)](https://github.com/tsinghuaking/Batch-Print/releases)
[![Download](https://img.shields.io/github/downloads/tsinghuaking/Batch-Print/total?label=Downloads)](https://github.com/tsinghuaking/Batch-Print/releases)

</div>

## 项目简介

**批量打印工具（Batch Print Tool）** 是一款运行在 Windows 上的本地小工具，用来**批量打印 Word / Excel / PDF**，
并支持逐文件设置 **双面 / 单面、打印份数、彩色 / 黑白、打印页码范围**。文件只在本机处理，全程不上传任何网络。

> 为什么需要它：Windows 自带右键「打印」无法逐项设置细节，而这个工具把它们集中到一个网页里，选好一次点「开始打印」即可。

主要特性：

- 📄 **支持 PDF / Word(.doc/.docx) / Excel(.xls/.xlsx) / PPT(.ppt/.pptx)**（V1.7 起 PPT 上传与打印完整可用） —— Word/Excel/PPT 由本机 Microsoft Office 直接打印，PDF 由系统默认阅读器打印（V2.0，需 Adobe / Edge / Chrome / WPS 等支持打印的程序），均不经过任何中间转换
- 🖨️ **逐文件精细设置**：双面（长边翻转 / 短边翻转）、份数、彩色 / 黑白、页码范围（如 `1-3`、`1,3,5-7`）
- 📋 **表格化任务列表**：自动按文件名排序，序号、文件、双面、份数、彩色、页码、**实时页数**、状态一目了然
- 🎯 **全局 + 单文件双层控制**：顶部「全局设置」选好后点「应用到全部」一次性下发，也可在表格里单独改某一行
- ⚫ **默认黑白**：新上传的文件默认按黑白打印，避免误打彩色浪费墨水
- 💾 **记住默认打印机**：界面点「设为默认」后，下次打开自动选中，无需每次下拉选择
- 🔄 **失败一键重打**：打印失败的文件会标记红色，提供「重新打印失败的文件」按钮单独重试，无需重头再来
- ✅ **真实状态回执（V1.8）**：不再「发出就算成功」——会查 Windows 打印队列确认任务真的打完了才显示绿色「已完成」；打印机没连、脱机、暂停、缺纸、卡纸、任务没进队列，一律显示红色「失败」并给出原因（鼠标悬停在状态上看完整说明）
- 🛑 **打印前体检 + 虚拟打印机拦截**：脱机 / 暂停 / 缺纸 / 卡纸 / 无墨粉等状态直接判失败；Microsoft Print to PDF、WPS PDF、XPS Document Writer 这类会弹「另存为」的会提前提示换真实打印机
- 🎨 **现代化界面**：参考 Neve 主题设计，苹果字体栈、圆角自定义下拉（不挤占布局、覆盖式展开）、柔和配色，头部带 LOGO 与「Batch Print 批量打印工具」标题
- 🔗 **头部快捷按钮**：右上角提供 GitHub 仓库跳转按钮，方便查看源码与新版本
- 🪟 **无黑框、普通浏览器打开**：基于 Python 标准库（无第三方 Web 框架），**双击即用系统默认浏览器打开网页**（无控制台黑窗）；用完点右上角「退出程序」即可停止后台服务。打印由本机 Office 与 WPS 完成，无需额外引擎
- ⚡ **打印提速**：直接调用本机 Office 与 WPS 打印，无中间转换；WPS 实例复用，批量打印越打越快

## 预览

<div align="center">
  <img src="docs/preview.png" alt="界面预览（V2.0）">
</div>

## 快速开始（普通用户，推荐）

1. 到 [Releases](https://github.com/tsinghuaking/Batch-Print/releases) 下载 **`BatchPrint.exe`**（单文件，自带本机打印能力，约 16MB）。
2. **双击** `BatchPrint.exe`：
   - 自动用系统默认浏览器打开打印页面（无黑框）；
   - 如未自动打开，请手动访问 `http://127.0.0.1:5001`。
3. 用完点页面右上角「退出程序」即可关闭窗口并停止后台服务。

> 如果 `5001` 端口已被占用（之前已开过一个），程序会直接打开浏览器复用已有服务，不会重复启动。

## 使用说明

1. **选打印机**：顶部下拉框选择真实打印机；点「刷新」重新读取；选好常用打印机后点「设为默认」。
2. **上传文件**：点中间虚线框或把文件拖入，可一次多选 PDF / Word / Excel；上传后自动按文件名排序，表格里可看到每个文件的实时页数。
3. **设参数**：
   - 全部一样：在「全局设置」行选好后点「应用到全部」；
   - 单个不同：在表格里每行单独改；
   - 页码写法：`1-3`（第 1~3 页）、`1,3,5-7`（指定页），留空 = 全部页。
4. **开始打印**：点「开始打印」：
   - PDF 提交给本机 WPS 静默打印，Word/Excel/PPT 提交给本机 Office 直接打印，无中间转换；
   - 每行状态来自打印队列的真实结果：核验一个文件通常几秒，打印机有问题时最多等约 1 分钟才判定；
   - 连续 2 个文件失败会自动停止后续任务（在日志里说明），避免一个个白等；
   - 若有失败，可点旁边的「重新打印失败的文件」单独重试。
5. **查看日志**：页面下方日志区有每次提交的打印机、设置与返回，失败时显示错误详情便于排查。

## 从源码运行（开发者）

```bash
pip install -r requirements.txt
python app.py
# 浏览器访问 http://127.0.0.1:5001
```

## 打包成 exe

```bash
pip install pyinstaller pywin32 pypdf
python build_exe.py
```

产物在 `dist/BatchPrint.exe`。脚本已用 `--add-data` 把 `templates/`、`assets/` 全部打进 exe，
发布时只需这一个文件（自包含、双击即用）。

> 注意：GitHub 网页拖拽上传附件有 25MB 限制；发布时用命令行
> `gh release create vX.Y "dist/BatchPrint.exe"` 上传（走 uploads API，支持到 2GB）。

## 目录结构

```
批量打印工具/
├── app.py              # 网页服务（Python 标准库 http.server，无第三方依赖）
├── print_core.py       # 打印核心：枚举打印机 / 本机 Office 直打 / WPS 打印 PDF / 页数统计
├── templates/
│   └── index.html      # 网页界面
├── requirements.txt
├── build_exe.py        # 打包脚本
├── LICENSE
└── .gitignore
```

## 常见问题

**1. 打印没出纸 / 提示失败？**
- 确认选的是**真实打印机**。「Microsoft Print to PDF / WPS PDF / Adobe PDF」是虚拟打印机，会弹「另存为」窗口，不适合静默批量打印。
- 去 Windows「设置 → 打印机」看该打印机是否处于「已暂停」或「脱机」状态。
- 若之前有失败的打印任务卡在队列里，先清空队列再重试。

**2. 电脑里那台 "WPS PDF" 名字带乱码？**
那是 WPS 安装时写入系统的坏名字（非本工具 bug），且它是虚拟打印机，建议别用来真打。

**3. 打印 Word / Excel / PPT 需要装什么？**
需本机安装 Microsoft Office（打印 Word/Excel/PPT）与 WPS Office（打印 PDF）。Word/Excel/PPT 通过 Office 的 COM 接口直接打印；PDF 显式调用 WPS 的 wps.exe 静默打印——**不依赖系统默认 PDF 阅读器**，所以即使把默认程序换成 KillerPDF 等不带打印功能的阅读器，也能正常打印。

**4. 上传的文件存在哪？**
临时存放在 `%USERPROFILE%/.batch_print/uploads/`，打印完不会自动删除，可手动清理。

**5. 打印时打印机没反应 / 特别慢？**
- 首次切换打印机时会枚举系统所有打印机（约 1~2 秒），之后会缓存 120 秒；
- 本工具直接调用本机 Office / WPS 打印，一般出纸很快；若仍无反应，请确认选的是真实打印机、且未处于「暂停 / 脱机」状态；若 WPS 进程卡死，在任务管理器结束所有 WPS 进程后重试；
- 虚拟打印机（Microsoft Print to PDF / WPS PDF / Adobe PDF）会弹「另存为」窗口，不适合静默批量打印。

**6. 选的是真实打印机，为什么还是显示「失败」？**
V1.8 起状态按打印队列的真实结果判定，不再一律报成功。常见原因：
- 打印机没开机 / 没连线 / 网络打印机地址变了（系统会显示「脱机」）；
- 缺纸、卡纸、机盖没关、墨粉用尽；
- 打印队列里卡着以前失败的任务，先去 Windows「打印机和扫描仪 → 打开打印队列」清空；
- PDF 长时间不入队：可能是 WPS 进程卡死，在任务管理器结束所有 WPS 进程后重试；或确认 WPS 已正确安装。
鼠标悬停在状态列可看完整原因，下方日志也有明细。

## 更新日志

### V2.0（2026-12-09）
- **PDF 改回系统默认阅读器打印**：不再依赖 WPS，使用 `os.startfile` 调用系统默认 PDF 阅读器的 print 动词，适配性更强——任何装了 Adobe / Edge / Chrome / WPS 等支持打印的阅读器的机器都能用
- **移除 WPS 依赖**：删掉 WPS 定位、注册表查询、安装目录扫描等全部 WPS 相关代码，exe 更轻量
- **兼容性提示**：若默认 PDF 程序不提供打印功能，会明确提示用户更换默认程序

### V1.9（2026-11-17）
- **PDF 改用 WPS 静默打印**：不再依赖「系统关联的 PDF 阅读器 + 右键打印」。把默认 PDF 程序换成 KillerPDF 等不提供打印动词的阅读器后也能正常打印
- **作业完成判定修正**：「作业被删除 / 已完成」等收尾状态不再被误判为失败，正常打完稳定显示绿色「已完成」
- **WPS 实例复用**：打印后不强杀 WPS 进程（强杀会破坏其单例机制导致后续打印不入队），批量打印更稳更快

### V1.8（2026-10-28）
- **状态不再假成功**：以前只要把任务发出去就显示「已完成」，打印机没连也一样。现在会查 Windows 打印队列，
  确认任务真的进了队列并且打完，才显示「已完成」
- **打印前体检**：脱机 / 暂停 / 缺纸 / 卡纸 / 机盖打开 / 无墨粉等状态直接判失败，不再白等
- **虚拟打印机拦截**：Microsoft Print to PDF、WPS PDF、XPS Document Writer 等会弹「另存为」的，直接提示换真实打印机
- **批量止损**：连续 2 个文件失败后自动停止后续任务，并在日志里写明
- **悬停看原因**：状态列鼠标悬停可看到完整的失败原因

### V1.7（2026-10-28）
- **修好 PPT 支持**：之前只写在说明里、实际上传会被拒，现已放行 `.ppt/.pptx`，并由本机 PowerPoint 直接打印
- **修正 PPT 页码打印**：原写法传错参数会报错，现按页码区间逐段提交，与 Word/Excel 一致
- **移除微信、小红书按钮**：界面右上角只保留 GitHub 仓库入口
- **清理死代码**：删掉 SumatraPDF / LibreOffice 的残留实现（`print_pdf`、`build_settings`、`find_soffice` 等），代码更轻
- **体积更小**：exe 由 20.7MB 降到 16.1MB（排除了用不到的 PIL / numpy）
- **文档同步**：修正 Python 版本徽标（3.8+），补齐 PPT 相关说明与更新日志

### V1.6（2026-08-19）
- 改为本机 Office 直打 + 系统 PDF 阅读器「右键打印」，移除 SumatraPDF / LibreOffice 依赖，出纸更快

### V1.5（2026-08-18）
- Neve 风格界面重做、表格化任务列表、失败一键重打

### V1.0（2026-08-18）
- 首个可用版本

## 第三方组件许可

- 本工具仅用 Python 标准库（无 Flask 等第三方 Web 框架）完成网页服务；打印由本机已安装的 Office 与系统 PDF 阅读器完成，不捆绑任何第三方打印引擎。
- 本项目以 MIT 许可发布（见 [LICENSE](LICENSE)）

## 许可证

本项目以 [MIT License](LICENSE) 发布。
