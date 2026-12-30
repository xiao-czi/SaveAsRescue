# SaveAsRescue · 另存助手

把**源文件已经不存在、但仍然开在 Office 里**的 PPT / Word / Excel 文档，重新**另存为本地文件**。

典型场景：在 U 盘里打开了一份 PPT/Word/Excel，还没保存就直接拔掉了 U 盘。此时 Office 里文档内容还在，但“另存为”会因为原来的盘符/文件已经不在了而失败（导出 PDF 却往往还能成功）。这个工具就是专门解决这一步：把当前内存里的文档内容完整另存到本地磁盘。

- 平台：Windows 10 / 11
- 支持：Office 2016 / 2019 / 2021 / 2024（通过 COM 自动化，无需安装 Python 或其它运行库）
- 免管理员权限：单文件 exe，普通权限运行即可

## 下载使用

到 [Releases](../../releases) 下载 `SaveAsRescue.exe`，双击即用，不需要装 Python、不需要管理员权限（约 13.7 MB）。

## 界面与功能

界面上没有任何监控、镜像、日志之类的多余内容，只有：

- **文档列表**：自动列出当前在 Office 中打开、但源文件已不存在的 PPT / Word / Excel 文档（每 2 秒自动刷新，拔盘后会自动出现）。
  - 每行显示类型徽标（PPT / DOC / XLS）、文件名、原路径、“源文件不存在 / 源文件存在”状态和“另存为…”按钮。
  - 右上角有一个可选的 **“显示全部打开的文档”** 复选框，默认不勾选；勾上后连源文件正常的文档也一起列出来。
  - 右上角还有 **“刷新”** 按钮，可手动立即扫描。
- **另存为…**：点每一行右侧的按钮，或直接双击该行，弹出 Windows 标准另存为窗口，选一个本地位置即可保存为 `.pptx / .docx / .xlsx`（也支持 `.pptm / .docm / .xlsm` 及旧版 `.ppt / .doc / .xls` 等格式）。
  - 成功后，当前在 Office 里打开的那篇文档本身也会指向这个新本地文件，可以继续编辑、直接 `Ctrl+S` 保存。
  - 成功弹窗里会显示另存方式与保存路径，并提供“打开文件 / 所在文件夹”按钮。
- **批量另存到文件夹…**：有多个源文件不存在的文档时，选一个本地文件夹，一次性全部另存出来；同名文件会自动编号（`xxx (1).pptx`）避免覆盖。完成后弹出逐个结果列表，可一键打开保存文件夹。
- **导出 PDF 保底**：如果某次原生格式实在另存不出来，失败提示框里会提供“导出 PDF 保底”按钮，先把内容保下来。

支持识别的文档扩展名：

| 类型 | 扩展名 |
| --- | --- |
| PPT | `.pptx` `.pptm` `.ppt` `.potx` `.potm` `.ppsx` `.ppsm` |
| Word | `.docx` `.docm` `.doc` `.dotx` |
| Excel | `.xlsx` `.xlsm` `.xls` `.xltx` |

## 用法步骤（U 盘被拔出的情况）

1. 拔掉 U 盘后，如果 Office 弹出了卡住的“另存为”窗口，先点 **取消**。
2. 打开 `SaveAsRescue.exe`（普通权限即可）。
3. 文档列表里会出现刚才那些“源文件不存在”的文档。
4. 点“另存为…”（或双击该行），选本地位置保存即可；有多个文档就点“批量另存到文件夹…”。

## 从源码运行

需要：Windows 10/11、Python 3.10+、本机装有 Office。

```powershell
python -m pip install -r requirements.txt
python app.py
```

## 打包成单文件 exe

```powershell
python -m pip install pyinstaller
python build.py
```

输出：`dist/SaveAsRescue.exe`（PyInstaller 单文件、无控制台窗口；不需要 Python、不需要管理员权限）。`build.py` 会自动带上 `customtkinter` 的数据文件、图标 `app.ico`，并排除 PIL / numpy 来减小体积。

## 测试

`tests/test_live.py` 是端到端集成测试，会真实启动 PowerPoint / Word / Excel：

1. 用 `subst` 把 `R:` 映射到一个临时目录，模拟 U 盘；
2. 在 `R:` 上各打开一篇 PPT、Word、Excel，并修改内容；另开一篇本地文档作对照；
3. 取消 `R:` 映射，模拟“直接拔盘”；
4. 验证三篇文档被标记为“源文件不存在”，且另存出的文件内容包含刚才的修改；
5. 强制让直接另存失败，验证临时盘符重建 / 快照兜底路径；
6. 验证 PDF 保底导出、对照文档不受影响、退出后临时缓存目录被删除、残留的 Office 自动化进程被清理。

```powershell
python -m unittest tests/test_live.py -v
```

运行测试需要本机安装 Office，且盘符 `R:` 未被占用。

## 工作原理

1. **发现文档**：通过 Windows 的 Running Object Table（ROT）绑定正在运行的 Office 文档对象，只读取已经打开的文档，**不会从磁盘重新打开文件**；`FullName` 不存在或所在盘符已经查不到（`QueryDosDevice`）就标记为“源文件不存在”。
2. **静默预缓存**：对未拔盘的非系统盘（可移动盘/外接盘）文档做周期性快照——PPT/Excel 用 `SaveCopyAs`，Word 用文件复制——存放在系统临时目录的 `SaveAsRescue_*` 下，程序退出（或超时强退）时自动删除；界面上不显示任何缓存/监控信息。
3. **另存流程**（在单独的 STA COM 工作线程里依次尝试）：
   - 直接调用原生 `SaveAs` / `SaveAs2`（Word 用 `SaveAs2`），把打开的文档重新锚定到用户选的本地目标路径；
   - PPT / Excel 若失败，改用非破坏性的 `SaveCopyAs` 导出原生副本；
   - 如果原盘符已经消失且有隐藏快照：把快照放进临时目录并按原路径排布，用 `subst` 临时映射回原盘符后重试 `SaveAs`，用完立即取消映射；
   - 都失败则把隐藏快照直接恢复到目标路径；
   - 最后仍不行才提示失败，并提供“导出 PDF 保底”。
   - 每次另存/导出都会做文件完整性校验（ZIP/OLE 文件头 + `[Content_Types].xml` 与 `ppt/`、`word/`、`xl/` 目录结构），避免产出损坏文件。
4. **退出清理**：关闭窗口时先停止后台工作线程并删除临时缓存目录，随后退出进程，不残留临时文件。

## 文件说明

| 文件 | 作用 |
| --- | --- |
| `app.py` | CustomTkinter 图形界面：文档列表、另存为/批量另存对话框、成功/失败结果弹窗 |
| `engine.py` | 后台 COM 工作线程：发现已打开文档、预缓存快照、多级另存与 PDF 兜底 |
| `winutils.py` | 盘符/路径工具、`subst` 临时盘符映射、Office 文件格式映射与完整性校验 |
| `build.py` | PyInstaller 单文件打包脚本（输出 `dist/SaveAsRescue.exe`） |
| `tests/test_live.py` | 端到端集成测试（模拟 U 盘拔出） |
| `app.ico` | 程序图标（窗口与 exe） |
| `requirements.txt` | 运行依赖：`pywin32>=306`、`customtkinter>=5.2` |

## 已知限制

- 只针对 Windows 上的 Microsoft Office 桌面版（需要本机已安装 Office 并支持 COM 自动化）。
- 预缓存只对**非系统盘**上的文档生效（系统盘上的普通文档本来也不会因拔盘消失）。
- 如果文档在拔盘前从未被扫描/缓存过，且 Office 自己也不再保留原文件内容，原生另存可能失败，此时只能使用“导出 PDF 保底”。
