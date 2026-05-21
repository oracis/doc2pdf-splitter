# A3 → A4 分割打印工具

将 A3 幅面的试卷/文档自动分割为 A4 可打印 PDF。上传 `.doc` / `.docx` → 一键下载分割后的 A4 PDF。

## 功能

- 拖拽/点击上传 Word 文档
- 自动识别页面方向，支持左右/上下分割
- 调用本机 Word 引擎转 PDF，无需额外依赖
- 临时文件自动清理

## 依赖

- Python 3.8+
- Microsoft Word（本机已安装）
- 依赖库：`flask` `pypdf` `pywin32`（首次启动自动安装 pypdf）

## 快速开始

```bash
pip install flask pywin32
python app.py
```

浏览器打开 http://localhost:5050

## 使用方法

1. 拖入或点击选择 `.doc` / `.docx` 文件
2. 选择分割方向（自动 / 左右 / 上下）
3. 点击"转换并下载 PDF"
4. 用 A4 纸打印输出文件

## 原理

```mermaid
flowchart LR
    A[.doc / .docx] -->|PowerShell Word COM| B[PDF]
    B -->|pypdf 裁切| C[A4 分割 PDF]
```
