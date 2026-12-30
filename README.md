# SaveAsRescue · 另存助手

让**源文件已不存在**（例如打开了 U 盘里的文件后 U 盘被直接拔出）但仍开在 Office 里的 PPT / Word / Excel 文档，重新**另存为本地文件**。

适用于 Windows 10/11，支持 Office 2016 / 2019 / 2021 / 2024。

## 功能

- **文档列表**：自动列出当前在 Office 中打开、但源文件已不存在的 PPT / Word / Excel 文档（每 2 秒自动刷新，拔盘后自动出现）。右上角可勾选“显示全部打开的文档”（默认不勾选）。
- **另存为…**：点每一行右侧的按钮或直接双击该行，弹出 Windows 标准另存为窗口，选本地位置即可保存为 `.pptx / .docx / .xlsx`。成功后，Office 中打开的这篇文档本身也会指向这个新本地文件，可以继续编辑、直接 Ctrl+S 保存。
- **批量另存到文件夹…**：有多个文档时，选一个本地文件夹一次性全部另存出来。
- **导出 PDF 保底**：若某次原生格式实在另存不出来，失败提示框里会提供“导出 PDF 保底”按钮。

界面上没有监控、镜像、日志之类的多余内容。

## 直接运行（源码）

需要：Windows 10/11、Python 3.10+、本机装有 Office。

```powershell
python -m pip install -r requirements.txt
python app.py
```

## 打包成单文件 exe

```powershell
python build.py
```

输出：`dist/SaveAsRescue.exe`（单个 exe，无需 Python、无需管理员权限）。

## 测试

`tests/test_live.py` 是端到端集成测试：会临时用 `subst` 把 `R:` 映射为模拟 U 盘，启动 PowerPoint / Word / Excel 各打开一篇文档，然后取消映射模拟“拔盘”，再验证三种文档的另存、PDF 保底导出以及退出后缓存清理。

```powershell
python -m unittest tests/test_live.py -v
```

运行测试需要本机安装 Office，且盘符 `R:` 未被占用；测试结束后会自动清理产生的 Office 自动化进程。

## 工作原理

1. 通过 Running Object Table（ROT）绑定正在运行的 Office 文档对象，**不会从磁盘重新打开文件**。
2. 对未拔盘的可移动盘/外接盘文档做静默预缓存（PPT/Excel 用 `SaveCopyAs`，Word 用文件复制），缓存在系统临时目录的 `SaveAsRescue_*` 中，程序退出时自动删除。
3. 另存时依次尝试：
   - 原生 `SaveAs` / `SaveAs2`（直接把打开的文档重新锚定到本地目标路径）；
   - PPT / Excel 回退到 `SaveCopyAs`；
   - 原盘符已消失时，用临时 `subst` 盘符映射挂载隐藏缓存后重试 `SaveAs`（用后立即移除映射）；
   - 从隐藏的本地临时快照恢复另存；
   - 最后才提示失败，并可选择导出 PDF 保底。
4. 每个导出的文件都会做完整性校验（ZIP/OLE 签名 + `[Content_Types].xml` 与目录结构），避免产出损坏文件。

## 文件说明

| 文件 | 作用 |
| --- | --- |
| `app.py` | CustomTkinter 图形界面与结果弹窗 |
| `engine.py` | 后台 COM 工作线程：发现文档、预缓存、另存流程 |
| `winutils.py` | 盘符/路径工具、subst 映射、Office 文件格式与完整性校验 |
| `build.py` | PyInstaller 单文件打包脚本 |
| `tests/test_live.py` | 端到端集成测试（模拟 U 盘拔出） |
| `app.ico` | 程序图标 |
