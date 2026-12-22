# EPLAN 2025 原生 API 插件 — 导出合并 DWG / DXF 工作台

> **编译目标**：EPLAN Electric P8 2025（`.NET Framework 4.8` / `x64`）  
> **插件程序集**：`EplanTools.EplAddin.DwgDxfMergePro.dll`（依赖开源 MIT 协议 `ACadSharp.dll` 及 `System.Memory` 系列库）  
> **注册动作名**：`EplanDwgDxfMergeProApi`（支持可选参数 `/FILTER:`、`/SELECT:`、`/OUTDIR:`、`/OUTNAME:`、`/ENGINE:acadsharp|autocad|dxf`）

## 核心特性

1. **三引擎自由切换（免 AutoCAD 亦可直出 DWG）**
   - **默认引擎：`ACadSharp 3.8.35` 免 AutoCAD 纯内存直合引擎**：无需本机安装 AutoCAD，直接合并输出 DWG / DXF，逐页隔离 `EPLFRAME`/`EPLFORMHEADER` 防报表串页，支持“图纸成块”与“散图”模式。
   - **高保真引擎：AutoCAD Core Console (`accoreconsole.exe`)**：支持多布局选项卡及原生 AutoCAD `PURGE` / `ZOOM E`。
   - **兜底引擎：内置纯代码 ASCII DXF 引擎**：零第三方库依赖。
2. **智能排版与左侧结构标识符标注**
   - 支持 **位置代号分行 / 高层代号分行 / 文档类型分行 / 连续网格 / 勾选先后排序 / 按页码降序 / 横向单行 / 纵向单列 / 多布局选项卡**。
   - 支持勾选 **“左侧标结构”**，在导出的 CAD 图纸左侧自动绘制对应颜色的 `=高层代号+位置代号` 标签与中文结构描述（位于 `EPLAN_STRUCTURE_LABEL` 图层），横向与纵向严格按图框对齐。
   - 支持 **“换行标记”**、**“同步选中”**、**“去3D布局”**（一键排除耗时的 3D 模型视图页）以及默认输出至当前项目 `<项目>.edb\DOC` 文件夹。
3. **实时预览与非阻塞导出进度**
   - 右侧支持图纸缩略图实时预览、列数/间距即时调整、滚轮平滑缩放与边界限制。
   - 导出过程采用 10 页分批调度 + 独立窗口实时倒计时与耗时统计，支持中途随时 **取消任务**。
4. **ShadowCopy 安全加载依赖**
   - 内置 `AppDomain.AssemblyResolve` 解析器，在 EPLAN `IEplAddInShadowCopy` 模式下自动解析同目录 `ACadSharp.dll` 等依赖。

## 在 EPLAN 2025 中加载使用

1. 下载 Release 中的插件压缩包（或自行编译 `bin\Release\` 目录）。
2. 打开 EPLAN 2025 -> `文件` -> `附加程序` -> `API`（或 `扩展 -> API 模块`）-> 点击 **加载**，选择 `EplanTools.EplAddin.DwgDxfMergePro.dll`（请保持同目录下的 `ACadSharp.dll` 等依赖 DLL 位于同一文件夹）。
3. 加载后在功能区 **自定义工具 -> 图纸导出合并 -> 导出合并 DWG/DXF** 或页导航器右键菜单 **导出合并DWG/DXF** 即可打开工作台。

## 从源码编译

```powershell
powershell -ExecutionPolicy Bypass -File "BuildAddIn.ps1"
```

默认引用 `C:\Program Files\EPLAN\Platform\2025.0.3\Bin` 与本地 NuGet 缓存中的 `ACadSharp 3.8.35`，编译产物输出至 `bin\Release\`。

## 开源协议

本项目基于 [MIT License](LICENSE) 开源。
