# PPT 工具脚本（Windows）

文件：`ppt_tools.py`

## 依赖

- Windows
- 安装 Microsoft PowerPoint
- Python 3.x

安装依赖：

```bash
pip install -r requirements.txt
```

## 功能

- `--rasterize`：每页导出为图片，然后生成“图片化”的新 `.pptx`（每页是一张全屏图片）
- `--rasterize-long-edge 1920` / `--rasterize-width` / `--rasterize-height`：图片化导出精度（像素）
- `--rasterize-keep-images`：图片化时保留导出的图片目录（默认会删除临时图片）
- `--export-images`：仅导出每页图片（不生成图片化PPT）
- `--export-images-dir`：仅导出图片的输出目录
- `--export-long-edge` / `--export-width` / `--export-height`：导出图片精度（像素）
- `--set-font FONT`：统一字体
- `--delete-notes`：删除全部备注
- `--extract-notes PATH`：提取全部备注到 txt/json
- `--import-notes PATH`：从 txt/json 导入备注写回 PPT（支持 `Slide 1:` 分块格式或一行对应一页）
- `--append-notes`：导入备注时追加到原备注末尾
- `--replace-missing-fonts FALLBACK_FONT`：把本机缺失字体替换成指定字体

## 示例

```bash
python ppt_tools.py --input test.pptx --set-font "微软雅黑" --replace-missing-fonts "微软雅黑" --delete-notes
python ppt_tools.py --input test.pptx --extract-notes notes.txt
python ppt_tools.py --input test.pptx --rasterize
python ppt_tools.py --input test.pptx --rasterize --rasterize-long-edge 3840
python ppt_tools.py --input test.pptx --export-images --export-long-edge 2560
python ppt_tools.py --input test.pptx --import-notes notes.txt
```

输出默认在 `out/` 目录。
