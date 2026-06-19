# image-to-pptx

スライド画像（16:9）を複数枚まとめてドラッグ&ドロップするだけで、ファイル名順に並んだ PowerPoint ファイルを自動生成するツール。

## セットアップ

```bash
pip install -r requirements.txt
```

## 起動

```bash
python app.py
```

ブラウザが自動で開きます（`http://localhost:7860`）。

## 使い方

1. 画像ファイルをドラッグ&ドロップ（PNG / JPEG / WebP 対応）
2. **PPTX を生成** ボタンをクリック
3. 生成された `output.pptx` をダウンロード

スライドはファイル名の数字順に自動ソートされます（例: `slide_1.png` → `slide_10.png` → `slide_50.png`）。

## スライドサイズ

PowerPoint 標準ワイド（16:9）: 33.867cm × 19.05cm
