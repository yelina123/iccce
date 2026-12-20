# 极简 PPT 原生墨迹批注小工具

平时完全静默地待在后台（没有托盘图标、没有悬浮窗、没有弹窗、没有黑框）；一旦用 Microsoft PowerPoint 进入**全屏放映**，就在放映屏幕底部中央自动出现一条极简工具栏，直接调用 **PowerPoint 原生墨迹**书写；翻页、换色、擦除都走 PowerPoint 自己的接口；按 `Esc` 退出放映时自动点掉“保留墨迹”确认框。

> 关键点：它**不画透明覆盖层**，只切换 PowerPoint 自己的画笔指针（`SlideShowView.PointerType`）和墨迹颜色（`PointerColor.RGB`）。所以写出来的就是 PPT 原生墨迹，可以随幻灯片一起保存、编辑、导出 PDF。

```
进入全屏放映时（屏幕底部中央）：

   ╭────────────────────────────────────────────────╮
   │  指针  画笔  橡皮  清除   ●   ◀   3/12   ▶     │
   ╰────────────────────────────────────────────────╯
      ▲ 当前工具高亮为红色；● 是颜色圆点，点一下换一个颜色
```

---

## 1. 环境要求

| 项目 | 要求 |
| --- | --- |
| 系统 | Windows 10 / 11（64 位） |
| 办公软件 | **Microsoft PowerPoint 桌面版** 2016 / 2019 / 2021 / 2024 / Microsoft 365 |
| 运行环境 | Python 3.9+（64 位）以及 `pywin32` |
| 权限 | 普通用户即可；建议和 PowerPoint 以相同权限运行（都用管理员或都不用） |

> 不支持 WPS 演示、PowerPoint 网页版、Mac 版 PowerPoint。对 WPS 不做任何操作，工具会一直安静待机。

---

## 2. 首次使用（两步）

### 第 1 步：安装依赖

```bat
pip install -r requirements.txt
```

### 第 2 步：打开 PowerPoint 的“保留墨迹”提示

工具靠自动点击 PowerPoint 的“保留墨迹”确认框来保留墨迹，所以请确认这个开关是打开的：

**文件 → 选项 → 高级 → 幻灯片放映 → 勾选“退出时提示保留墨迹注释” → 确定**

> 如果这个选项没勾选，PowerPoint 退出放映时会**不弹窗、直接丢弃墨迹**，工具无从点击。这是 PowerPoint 自身的开关，工具不会擅自修改你的 Office 设置。

建议顺手再做一件事（可选）：同一区域取消勾选“显示弹出工具栏”，放映时左下角就不会再出现 PowerPoint 自带的半透明按钮。

---

## 3. 启动与开机自启

### 方式 A：直接静默运行（推荐先这样试用）

```powershell
pythonw ppt_ink_tool.py
```

- 用 `pythonw`（而不是 `python`）启动才没有黑框。
- 启动后**看不到任何界面**是正常的：后台线程每 0.7 秒检查一次 PowerPoint 是否在放映，平时不显示任何窗口。
- 单实例运行：重复启动会自动退出。

### 方式 B：开机自启（一条命令）

在工具目录打开 PowerShell：

```powershell
powershell -ExecutionPolicy Bypass -File .\install_startup.ps1
```

脚本会：

1. 在当前用户的“启动”文件夹创建快捷方式 `PPT原生墨迹批注.lnk`（目标为 `pythonw.exe ppt_ink_tool.py`）；
2. 立刻在后台静默启动一次。

卸载自启：`Win + R` 输入 `shell:startup` 回车，删除 `PPT原生墨迹批注.lnk` 即可。

### 方式 C：打包成单个 exe（可选，适合分发给别人）

```powershell
pip install pyinstaller
pyinstaller -F -w -n PptInkTool ppt_ink_tool.py
```

产物在 `dist\PptInkTool.exe`。之后把自启快捷方式的目标改成这个 exe 即可（`-w` 表示无控制台）。

---

## 4. 怎么用

1. 正常打开 PowerPoint 并开始放映（`F5` / `Shift+F5` / 幻灯片放映 → 从头开始）。
2. 一进入**全屏放映**，工具栏就会出现在放映所在屏幕的底部中央（多显示器 / 演示者视图下，跟随全屏放映那一块屏幕），并**自动切到红色原生画笔**。
3. 直接在幻灯片上按住鼠标左键书写即可；写得不对按 `Esc` 前可以随时用“橡皮”或“清除”。
4. 放映中仍可正常使用 PowerPoint 自带快捷键（`Esc` 退出、方向键翻页、`Ctrl+P` 画笔、`Ctrl+E` 橡皮、`Ctrl+A` 箭头等），工具栏上的高亮会跟随变化。
5. 按 `Esc` 退出放映时，PowerPoint 弹出是否保留墨迹的确认框，工具会在约 0.15 秒内自动点“保留”。墨迹随即成为幻灯片上的正式墨迹对象。
6. **记得按 `Ctrl+S` 保存演示文稿**——工具只负责“保留墨迹”，不会替你保存文件。

### 工具栏按钮

| 按钮 | 作用 | 调用的 PowerPoint 原生能力 |
| --- | --- | --- |
| 指针 | 切回箭头，方便点击超链接 / 触发动画 / 点击翻页 | `PointerType = ppSlideShowPointerArrow (1)` |
| 画笔 | 切回原生画笔 | `PointerType = ppSlideShowPointerPen (2)`，并设置 `PointerColor.RGB` |
| 橡皮 | 原生橡皮擦，按住左键划过墨迹即可擦除 | `PointerType = ppSlideShowPointerEraser (5)` |
| 清除 | 清除当前放映视图里的墨迹 | `SlideShowView.EraseDrawing()` |
| ● 颜色圆点 | 按 **红 → 蓝 → 绿 → 黄** 循环换色，并自动切回画笔；圆点显示当前颜色 | `PointerColor.RGB` |
| ◀ / 页码 / ▶ | 上一页 / 当前页/总页数 / 下一页；带动画时先走动画，和键盘翻页一致 | `SlideShowView.Previous()` / `Next()` |

> 工具栏是“不抢焦点”的置顶小窗：点按钮不会把键盘焦点从放映窗口抢走，所以点完按钮直接继续画、继续按 `Esc` 都没问题。

### 退出时会发生什么

```
按下 Esc
  → PowerPoint 结束放映，弹出“是否保留墨迹？”对话框
  → 工具的后台监视线程发现 POWERPNT.EXE 的对话框里有“墨迹 / ink”字样和“保留 / Keep / 是”按钮
  → 自动点击“保留”
  → 工具栏自动隐藏，回到完全静默状态
```

如果没画任何墨迹，PowerPoint 不会弹这个框，工具栏同样会自动隐藏。

---

## 5. 可调配置

都在 `ppt_ink_tool.py` 顶部的“可按需修改的配置”一节，改完重启工具生效：

| 常量 | 默认 | 说明 |
| --- | --- | --- |
| `AUTO_PEN_ON_SHOW` | `True` | 进入全屏放映时是否自动切到画笔。设为 `False` 则只显示工具栏、不动指针 |
| `PEN_COLORS` | 红 / 蓝 / 绿 / 黄 | 颜色圆点循环的 RGB 与名称列表 |
| `TOOLBAR_BOTTOM_MARGIN` | `34` | 工具栏距屏幕底边的像素距离 |
| `POLL_IDLE_SEC` / `POLL_SHOW_SEC` | `0.7` / `0.3` | 非放映 / 放映中的状态轮询间隔（秒） |
| `DIALOG_SCAN_SEC` | `0.15` | 扫描“保留墨迹”对话框的间隔（秒） |

---

## 6. 它是怎么实现的

- **平时静默**：`pythonw` + 隐藏的 Tk 窗口，不创建托盘，不显示任何窗口。用一个命名互斥体保证单实例。
- **检测全屏放映**：后台工作线程每 0.3~0.7 秒通过 COM 附着到正在运行的 `PowerPoint.Application`（`GetActiveObject`，**不会主动启动 PowerPoint**），读取 `SlideShowWindows`，只认 `SlideShowWindow.IsFullScreen` 为真的放映窗口。取完即释放引用，避免 PowerPoint 关闭后进程残留。
- **原生墨迹书写**：`SlideShowView.PointerType`（画笔 2 / 橡皮 5 / 箭头 1）和 `PointerColor.RGB`，全部由 PowerPoint 自己完成鼠标绘制与墨迹缓存，工具不监听、不拦截、不模拟鼠标轨迹。
- **翻页**：`SlideShowView.Next()` / `Previous()`；翻页后若 PowerPoint 把指针重置成了箭头，而之前是画笔/橡皮，会再恢复一次。
- **工具栏窗口**：Tk `Toplevel`，无边框、圆角、置顶，启动时就加上 `WS_EX_NOACTIVATE | WS_EX_TOOLWINDOW` 扩展样式，显示/刷新置顶时都用 `SWP_NOACTIVATE`，所以既不会出现在 Alt+Tab 里，也不会把放映窗口的焦点抢走；即使首次映射意外抢到焦点，也会立刻把前台窗口还给放映窗口。
- **自动保留墨迹**：独立线程每 0.15 秒枚举可见顶层窗口，只看 `POWERPNT.EXE` 进程的对话框，按“同时出现墨迹/ink 关键词 + 保留/Keep/是按钮”的规则识别，然后 `PostMessage(BM_CLICK)`。不依赖固定坐标，也不使用容易误触的 `SendKeys`。内置简体中文、繁体中文、英文词条，并附带常见日文/韩文词条。
- **不干扰**：不联网、不写注册表、不改 PowerPoint 设置；只会在 `%LOCALAPPDATA%\PptInkTool\ppt_ink_tool.log` 写一份滚动日志（≤ 256 KB）。

---

## 7. 常见问题

**Q1：进入全屏放映了，但一直不出现工具栏？**

按顺序排查：

1. 确认是 Microsoft PowerPoint 桌面版，并且是**全屏**放映（不是编辑视图、阅读视图或窗口化放映）；
2. 确认工具在运行：任务管理器里能看到 `pythonw.exe`（或 `PptInkTool.exe`），且只有一个；
3. 是否 PowerPoint 以管理员身份运行，而工具没有？两者权限不一致时 COM 无法附着，请保持同一权限；
4. 查看日志 `%LOCALAPPDATA%\PptInkTool\ppt_ink_tool.log`，搜索“探测放映状态失败”或“COM 初始化失败”。

**Q2：退出放映后墨迹没保留？**

1. 90% 的情况是 PowerPoint 的“退出时提示保留墨迹注释”没勾选（见第 2 步）；
2. 打开日志搜索“检测到墨迹确认框”；如果日志里没有这一行，说明对话框文字没有被识别（可能是非中/英/日/韩界面，或 Office 版本对话框结构特殊），把日志和 PowerPoint 版本发出来即可补充词条；
3. 如果日志里有“已自动点击”，但墨迹仍没保留，请确认当时 PowerPoint 没有同时弹出别的模态对话框。

**Q3：工具栏挡住了幻灯片底部内容？**

改 `TOOLBAR_BOTTOM_MARGIN` 调整上下位置；或者按 `Esc` 退出后把工具栏代码里的底部居中改到顶部（`compute_toolbar_position`）。

**Q4：为什么点“画笔”后没有立刻变成笔？**

工具栏点击是异步交给后台线程执行的，正常 0.1 秒内就会切换，栏上的“画笔”按钮会变红。若日志里有“设置指针类型失败”，通常是 PowerPoint 当时正忙或不在放映中。

**Q5：怎么彻底停掉 / 卸载？**

- 停掉：任务管理器结束 `pythonw.exe`（若你还跑着其他 Python 脚本，请到“详细信息”里按命令行区分）或结束 `PptInkTool.exe`；
- 删除自启快捷方式：`shell:startup` 里删掉 `PPT原生墨迹批注.lnk`；
- 删除日志目录 `%LOCALAPPDATA%\PptInkTool` 即可，工具不写其他地方。

**Q6：工具会保存我的 PPT 吗？**

不会。它只在退出放映时替你点“保留”，把墨迹留在当前打开的演示文稿里，是否保存、另存为哪里仍由你决定。

---

## 8. 已知限制

- 仅支持 Windows 上的 Microsoft PowerPoint 桌面版；WPS、网页版、Mac 版不受支持。
- “自动点击保留墨迹”依赖 PowerPoint 的那个确认框，且该提示必须在 PowerPoint 选项里开启；内置词条以简体中文、繁体中文、英文为主，另附常见日文/韩文词条，其他语言界面可能无法自动识别。
- “清除”按钮调用 `EraseDrawing()`，不同 PowerPoint 版本对“当前页 / 整个放映”的清除范围可能有细微差异；它是不可撤销的（对放映中的墨迹而言），请谨慎使用。
- 本工具不修改 PowerPoint 的任何设置，也不替你按 `Ctrl+S` 保存文件。
- 本仓库的自动化测试是在非 Windows 环境用模拟 COM/Win32 对象完成的，真机上的 PowerPoint 版本差异请以日志为准。

---

## 9. 文件清单

| 文件 | 说明 |
| --- | --- |
| `ppt_ink_tool.py` | 主程序（单文件，含工具栏、COM 工作线程、对话框监视） |
| `requirements.txt` | Python 依赖（`pywin32`） |
| `install_startup.ps1` | 创建开机自启快捷方式并后台启动（当前用户，无需管理员） |
| `README.md` | 本说明 |
