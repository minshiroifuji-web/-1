# スズケン 仕入伝票 データ抽出ツール

Google Drive の仕入伝票写真を読み取り、仕入金額をまとめた Excel を自動生成します。

## 事前準備

### 1. Google Drive API の認証情報を取得

1. [Google Cloud Console](https://console.cloud.google.com/) を開く
2. プロジェクトを作成（または既存を選択）
3. 左メニュー → **API とサービス** → **ライブラリ** → `Google Drive API` を有効化
4. 左メニュー → **API とサービス** → **認証情報** → **認証情報を作成** → **OAuth クライアント ID**
5. アプリケーションの種類: **デスクトップアプリ**
6. ダウンロードした JSON を `credentials.json` としてこのフォルダに配置

### 2. 環境変数を設定

```bash
export ANTHROPIC_API_KEY="sk-ant-..."
```

### 3. 依存パッケージをインストール

```bash
pip install -r requirements.txt
```

## 実行

```bash
python extract_invoice_data.py
```

初回実行時はブラウザが開き、Google アカウントへの認証を求められます。  
認証後、`token.json` が自動生成され、次回以降は不要です。

## 出力

`スズケン_仕入金額_2604.xlsx` が生成されます。

| シート | 内容 |
|--------|------|
| 仕入金額サマリ | 伝票ごとの日付・番号・小計・税・合計一覧 |
| 明細一覧 | 全伝票の商品明細（商品名・数量・単価・金額） |

## Google Drive フォルダ構成

```
マイドライブ
└── 仕入伝票フォルダ
    └── スズケン
        └── 26.4月分      ← ここの画像を読み取ります
            ├── IMG_001.jpg
            ├── IMG_002.jpg
            └── ...
```
