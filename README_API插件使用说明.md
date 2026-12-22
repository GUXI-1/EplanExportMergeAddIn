# EPLAN 2025 原生 API 插件 v3.0（三引擎版）— 导出合并 DWG / DXF 工作台

> **编译目标**：EPLAN Electric P8 2025.0.3（`.NET Framework 4.8` / `x64`）  
> **插件程序集**：`bin\Release\EplanTools.EplAddin.DwgDxfMergePro.dll`（同目录附带开源 MIT 协议 `ACadSharp.dll` 及 `System.Memory` 依赖）  
> **注册动作名**：`EplanDwgDxfMergeProApi`（支持可选参数 `/FILTER:`、`/SELECT:`、`/OUTDIR:`、`/OUTNAME:`、`/ENGINE:acadsharp|autocad|dxf`）

## v3.0 核心特性
1. **三引擎自由切换（免 AutoCAD 亦可直出 DWG）**：
   - **默认引擎：`ACadSharp 3.8.35` 免 AutoCAD 纯内存直合引擎** — 无需本机安装 AutoCAD，毫秒~秒级直出 DWG/DXF，逐页隔离 `EPLFRAME`/`EPLFORMHEADER` 防报表串页，已修复 `TableStyle`、`Hatch`、`RasterImage`、`TextEntity.AlignmentPoint` 四项底层兼容问题，通过 AutoCAD 2027 `AUDIT` **0 错误**验证（支持“图纸成块”与“散图”两种模式）。
   - **高保真引擎：AutoCAD Core Console（`accoreconsole.exe`）** — 支持“多布局选项卡”及原生 AutoCAD `PURGE` / `ZOOM E`。
   - **兜底引擎：内置纯代码 ASCII DXF 引擎** — 零第三方库依赖（搭配 ODA 可转 DWG）。
2. **EPLAN 导出方案临时托管与自动还原**：导出前可按“高级设置”临时设置符号成块 / 表格成块 / 图框成块 / 不可见属性，导出完成后或异常退出时自动恢复用户原始方案配置（只读内置方案安全跳过）。
3. **内存直读页面与中文结构描述**：直接通过 `Eplan.EplApi.DataModel` 读取 `Project.Pages`、`PAGE_COUNTERPAGENUMBER (25020)` 与 `Project.GetLocationObjects()`，0.4 秒加载 197 页与全部中文结构描述。
4. **更丰富的排序与分组换行**：支持“位置代号分行 / 高层代号分行 / 文档类型分行 / 连续网格 / 勾选先后排序 / 按页码降序 / 横向单行 / 纵向单列 / 多布局选项卡”，并支持直接选中页面或结构分组节点打“换行标记”。
5. **ShadowCopy 安全加载依赖**：内置 `AppDomain.AssemblyResolve` 解析器，在 EPLAN `IEplAddInShadowCopy` 模式下自动从插件原目录解析 `ACadSharp.dll` 依赖。

## 在 EPLAN 2025 中加载 / 卸载
- **加载**：EPLAN 2025 -> `扩展`（或 `文件 -> 附加程序 -> API`）-> `API 模块` -> 点击 `加载` -> 选择 `bin\Release\EplanTools.EplAddin.DwgDxfMergePro.dll`（请保持同目录下的 `ACadSharp.dll` 等依赖 DLL 一起存放）。
- **入口**：功能区自动显示 `自定义工具 -> 图纸导出合并 -> 导出合并 DWG/DXF`。
- **重新编译**：
```powershell
powershell -ExecutionPolicy Bypass -File "g:\Ai Antigravity\EPLAN\EplanExportMergeAddIn\BuildAddIn.ps1"
```
