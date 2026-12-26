# Excel 逐行复制（F1 逐条入剪贴板）

Windows 小工具：读取 Excel 当前选中的单元格区域，按 F1 一次一条地复制到系统剪贴板，适合往网页、系统表单里逐格粘贴的场景。

## 功能

- 启动时读取 Excel **当前选区**（不写死行列，单格 / 单行 / 单列 / 多行多列都支持），全部内容压入队列
- 全局热键 **F1**：每按一次取出一条放入系统剪贴板，并在控制台打印内容
- 全部取完后弹出提示框「全部复制完成」
- 空单元格自动转为空字符串
- Ctrl+C 退出

## 环境要求

- Windows
- Python 3.8+
- 依赖：`pywin32`、`pyperclip`、`keyboard`

```bash
pip install pywin32 pyperclip keyboard
```

## 使用步骤

1. 打开 Excel，**手动框选**要复制的单元格区域（保持 Excel 打开）
2. 运行程序：

```bash
python excel_f1_clipboard.py
```

3. 控制台会显示读取到的行数、列数和条目数
4. 切换到目标窗口，每按一次 **F1** 粘贴一条
5. 全部取完后弹出提示，按 **Ctrl+C** 退出

## 注意

- 程序通过 `GetActiveObject("Excel.Application")` 连接**已经在运行**的 Excel 实例，因此必须先打开 Excel 再启动程序
- `keyboard` 库注册全局热键需要**管理员权限**，否则热键不生效或启动报错
- F1 被全局拦截（`suppress=True`），不会再触发 Excel 的帮助窗口

## 打包成单文件 exe

```bash
pip install pyinstaller
pyinstaller -F -n ExcelF1复制 excel_f1_clipboard.py
```

生成位置：`dist\ExcelF1复制.exe`

- **exe 必须以管理员身份运行**（右键 → 以管理员身份运行，或在属性 → 兼容性中勾选“以管理员身份运行此程序”）
- 不要加 `-w`，否则控制台被隐藏、看不到打印内容
- 如需双击即提权，可在打包时追加 `--uac-admin`

## License

MIT
