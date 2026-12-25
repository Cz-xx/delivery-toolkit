# delivery-toolkit 接单交付工具

One-command client delivery packages. Local only — no uploading/posting/messaging.
一键生成接单交付包。仅本地处理，不上传、不发帖、不私信。

## Usage / 用法

```bash
pip install -r requirements.txt

# Images: compress, resize, rename in order, zip + delivery note
# 图片：压缩、改尺寸、顺序改名，打包 zip + 交付说明
python3 deliver.py images <dir> [--out DIR] [--max-width 1600] [--quality 85] [--prefix delivery]

# Excel: trim, drop empty/duplicate rows, numeric summary, zip + delivery note
# Excel：去空格/空行/重复行，数值汇总，打包 zip + 交付说明
python3 deliver.py excel <file.xlsx> [--out DIR]
```

Each run produces a delivery folder (files + `交付说明.txt` + manifest/report) and a `.zip`.
每次生成交付文件夹（文件 + 交付说明 + 清单/报告）及同名 `.zip`。

## Smoke test / 实跑示例

```bash
python3 examples/make_samples.py
python3 deliver.py images examples/sample-images --out delivery-images-demo
python3 deliver.py excel examples/sample.xlsx --out delivery-excel-demo
```

## License
MIT
