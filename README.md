# 办公文件全能压缩工具 (Office Compressor)

一站式本地办公文件压缩工具，纯离线本地处理，无需上传云端，保护文件隐私。

## 直接下载使用（Windows 免安装版）

普通用户无需安装 Python 环境，直接前往 Releases 页面下载 `OfficeCompressor.exe` 即可双击运行：

- **下载地址**：[Releases 最新版下载](https://github.com/xuyiliang/office-compressor/releases/latest)

## 支持格式

- **图片**：`.jpg` / `.jpeg` / `.png` / `.webp` / `.bmp` / `.tif` / `.tiff`
- **PDF**：`.pdf`（无损保留可选文字与矢量排版，压缩内嵌图片与流；目标大小模式下必要时才自动栅格化兜底）
- **现代 Office**：`.docx` / `.xlsx` / `.pptx` / `.docm` / `.xlsm` / `.pptm`（内部图片智能降采样与重编码，自动更新 `.rels` 与 `[Content_Types].xml`）
- **旧版 Office**：`.doc` / `.xls` / `.ppt`（调用本机已安装的 Microsoft Office 或 WPS COM 接口自动转换并压缩）

## 核心特性

1. **全窗口拖拽添加**：支持直接将单个或多个文件、整个文件夹拖入窗口任意位置
2. **四档预设压缩**：`轻度`、`均衡（推荐）`、`强力`、`极限`
3. **按目标大小压缩**：指定目标体积（如 `5 MB` / `500 KB`），自动寻优压至目标大小以内
4. **批量文件夹压缩**：输出到指定目录时自动保持原文件夹层级结构
5. **防膨胀保护**：若压缩后体积未减小，自动保留原文件
6. **桌面窗口 + 命令行 + 独立 `.exe`**：不带参数启动图形界面，带参数直接走命令行批处理

## 从源码运行与打包

### 1. 安装依赖
```bash
pip install -r requirements.txt
```

### 2. 启动图形界面
```bash
python main.py
```

### 3. 命令行用法
```bash
# 按均衡档位压缩整个文件夹并输出到新目录（保持子目录结构）
python main.py "D:\工作文档" -o "D:\压缩结果" -l balanced

# 将单个超大 PPTX 尽量压到 5 MB 以内
python main.py "汇报.pptx" -t 5

# 将 PDF 压到 500 KB 以内并覆盖原文件
python main.py "合同.pdf" --target-kb 500 --overwrite
```

### 4. 打包为独立 `.exe`
```bash
python build_exe.py
# 若需要同时打包纯控制台 CLI 版：
python build_exe.py --cli
```
生成的可执行文件位于 `dist\OfficeCompressor.exe`。

## 开源协议

本项目基于 [MIT License](LICENSE) 开源。
