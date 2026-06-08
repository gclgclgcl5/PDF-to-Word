# PDF 转 Word 桌面工具

一个基于 Python + Tkinter + pdf2docx 的 Windows 桌面应用，可将 PDF 文件一键转换为 Word（.docx）文档，并支持打包为独立 `.exe` 文件。

## 快速开始

### 普通用户（无需 Python）

1. 从 [Releases](https://github.com/YOUR_USERNAME/PDFchangeWord/releases) 下载 `PDF转Word.exe`（若已发布）
2. 双击运行即可使用

### 开发者

```bat
git clone https://github.com/YOUR_USERNAME/PDFchangeWord.git
cd PDFchangeWord
python -m venv venv
venv\Scripts\activate
pip install -r requirements.txt
python main.py
```

打包为 exe：双击运行 `build.bat`，产物位于 `dist\PDF转Word.exe`。
## 功能特点

- 图形界面简洁，固定窗口 500×300
- 选择单个 PDF 文件，一键转换
- 支持自定义 Word 保存目录，未设置时默认保存在 PDF 同目录
- 转换过程显示页码进度（进度条 + 状态文字）
- 后台线程转换，界面不卡死
- 输出文件同名 `.docx`，已存在则覆盖
- 转换成功后自动打开文件夹并选中生成的 Word 文件
- 友好的错误提示（文件损坏、加密、权限不足等）

## 环境要求

- Windows 10 / 11
- Python 3.9 或更高版本
- 建议使用虚拟环境

## 项目结构

```
PDFchangeWord/
├── main.py           # 主程序（GUI + 转换逻辑）
├── requirements.txt  # Python 依赖
├── build.bat         # 一键安装依赖并打包
├── README.md         # 说明文档
├── LICENSE           # MIT 许可证
├── .gitignore        # Git 忽略规则
└── app.ico           # （可选）应用图标，打包时使用
```

## 源码运行

### 1. 克隆并进入项目目录

```bat
git clone https://github.com/YOUR_USERNAME/PDFchangeWord.git
cd PDFchangeWord
```

### 2. 创建并激活虚拟环境（推荐）

```bat
python -m venv venv
venv\Scripts\activate
```

### 3. 安装依赖

```bat
pip install -r requirements.txt
```

### 4. 运行程序

```bat
python main.py
```

### 5. 使用步骤

1. 点击「选择文件」，挑选一个 `.pdf` 文件
2. （可选）点击「选择目录」指定 Word 保存位置；不设置则保存在 PDF 同目录，也可点击「默认」恢复
3. 点击「开始转换」
4. 等待进度条走完
5. 弹出成功提示后，会自动打开文件夹并选中生成的 Word 文件

## 打包为独立 exe

### 方式一：使用 build.bat（推荐）

1. 确保已安装 Python 并加入 PATH
2. 双击运行 `build.bat`
3. 等待完成后，在 `dist\PDF转Word.exe` 获取可执行文件

### 方式二：手动打包

```bat
pip install -r requirements.txt

REM 查找 PyMuPDF 目录
python -c "import fitz, os; print(os.path.dirname(fitz.__file__))"

REM 假设输出目录为 site-packages\pymupdf
pyinstaller --noconfirm --clean --onefile --windowed ^
  --name "PDF转Word" ^
  --add-binary "路径\mupdfcpp64.dll;." ^
  --add-binary "路径\_mupdf.pyd;." ^
  --hidden-import=fitz ^
  --hidden-import=pdf2docx ^
  main.py
```

### 如何找到 PyMuPDF 的 DLL

在命令行执行：

```bat
python -c "import fitz, os, glob; d=os.path.dirname(fitz.__file__); print('目录:', d); print('DLL:', glob.glob(d + '/*.dll'))"
```

常见路径与文件名：

- `site-packages\pymupdf\mupdfcpp64.dll`（64 位 Windows，新版 PyMuPDF）
- `site-packages\pymupdf\_mupdf.pyd`
- 旧版可能位于 `site-packages\fitz\` 目录

`build.bat` 会自动扫描 `fitz` 与 `pymupdf` 两个目录下的 DLL 和 PYD 文件。

### 添加应用图标（可选）

1. 准备一个 `app.ico` 文件放在项目根目录
2. `build.bat` 会自动检测并添加 `--icon=app.ico`

### 打包体积优化说明

`build.bat` 已排除部分无关模块（如 `matplotlib`、`scipy` 等）以减小体积。  
`pdf2docx` 依赖 `PyMuPDF`、`python-docx`、`numpy` 等，这些无法完全剔除。

## 技术说明

### 进度回调

官方 `pdf2docx` 库未提供原生 `progress_callback` 参数。本项目通过自定义 `ProgressConverter` 类，在 `parse_pages()` 中逐页触发 `callback(page, total)`，再通过 `queue.Queue` + `root.after()` 将进度安全更新到 Tkinter 主线程。

### 异常处理

程序会捕获并友好提示以下情况：

| 情况 | 提示 |
|------|------|
| PDF 加密/需密码 | 不支持加密文件 |
| 文件损坏 | 解析页面失败 |
| 无写入权限 | 检查占用或只读 |
| 未选择文件 | 请先选择 PDF |

## 常见问题

### Q: 打包后 exe 运行报错，提示找不到 DLL？

A: 确认 `--add-binary` 路径正确，DLL 与 `_mupdf.pyd` 都已包含。可重新运行 `build.bat`，脚本会自动扫描 PyMuPDF 目录。

### Q: 转换后 Word 排版与 PDF 不一致？

A: `pdf2docx` 基于版面分析，对扫描版 PDF（纯图片）效果较差，建议使用文字版 PDF。

### Q: 能否一次转换多个文件？

A: 当前版本为单文件模式。如需批量，可将 `askopenfilename` 改为 `askopenfilenames` 并循环转换。

## 发布到 GitHub

本地已完成 Git 初始化后，可按以下步骤关联远程仓库：

```bat
# 在 GitHub 上新建空仓库 PDFchangeWord 后执行
git remote add origin https://github.com/YOUR_USERNAME/PDFchangeWord.git
git branch -M main
git push -u origin main
```

也可使用 GitHub CLI：

```bat
gh repo create PDFchangeWord --public --source=. --remote=origin --push
```

## 许可证

本项目采用 [MIT License](LICENSE) 开源。`pdf2docx` 等第三方依赖遵循各自上游协议。
