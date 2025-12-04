# 稟議書・決裁文書ドラフト生成アプリ

社内稟議書・決裁文書のドラフトを自動生成するWebアプリケーションです。フォームに入力するだけで、標準フォーマットに沿った稟議書を自動生成し、Word (.docx) およびPDF形式でエクスポートできます。

## 🎯 主な機能

- **複数テンプレート対応**: 通常稟議、契約稟議、設備投資稟議など、複数の稟議タイプをサポート
- **動的フォーム生成**: 選択したテンプレートに応じて、必要な入力フォームが自動生成されます
- **リアルタイムプレビュー**: 入力内容をその場でプレビュー表示
- **バリデーション**: クライアント側・サーバ側の両方で入力チェック
- **複数形式でエクスポート**: Word (.docx)、PDF、プレーンテキストに対応
- **セキュリティ対策**: HTMLエスケープ、パストラバーサル防止などの基本的なセキュリティ対策実装
- **拡張性**: テンプレートの追加・変更が容易な設計

## 📁 プロジェクト構成

```
my-app/
├── app/
│   ├── main.py     # Pythonサーバ（HTTPサーバ + API）
│   └── ui.html     # フロントエンドUI（HTML + CSS + JavaScript）
└── README.md       # このファイル
```

**注意**: この構成は変更しないでください。`main.py` と `ui.html` は常にセットで更新する設計になっています。

## 🚀 ローカル環境での起動方法

### 1. 必要なライブラリのインストール

以下のPythonライブラリが必要です：

```bash
pip install python-docx reportlab
```

**各ライブラリの役割:**
- `python-docx`: Word文書 (.docx) の生成
- `reportlab`: PDFファイルの生成

### 2. サーバの起動

プロジェクトのルートディレクトリから以下のコマンドを実行します：

```bash
python app/main.py
```

以下のようなメッセージが表示されれば起動成功です：

```
============================================================
稟議書・決裁文書ドラフト生成アプリ - Webサーバ
============================================================
Starting server on port 8000...
Access URL: http://localhost:8000/

依存ライブラリの状態:
  - python-docx (Word export): OK
  - reportlab (PDF export): OK

Press Ctrl+C to stop the server.
============================================================
```

### 3. ブラウザでアクセス

ブラウザで以下のURLにアクセスしてください：

```
http://localhost:8000/
```

### 4. アプリの使い方

1. **テンプレート選択**: プルダウンから稟議の種類を選択
2. **フォーム入力**: 表示されたフォームに必要事項を入力（必須項目は★マーク付き）
3. **プレビュー生成**: 「プレビュー生成」ボタンをクリック
4. **エクスポート**: 右側のプレビューエリアで「Word出力」「PDF出力」ボタンをクリック

## 🌐 GitHub上での利用方法

このアプリケーションは、GitHub上でも同じように動作するように設計されています。

### GitHub Codespaces で実行する場合

1. GitHubリポジトリでCodespacesを開く
2. ターミナルで以下を実行：

```bash
pip install python-docx reportlab
python app/main.py
```

3. Codespacesが自動的にポート8000をフォワードするので、表示されるURLをクリック

### GitHub Pagesで公開する場合（静的ホスティング）

**注意**: GitHub Pagesは静的サイトのホスティングのみ対応しているため、バックエンドAPI（Word/PDF生成）は利用できません。

完全な機能を使うには、以下のいずれかの方法を推奨します：
- GitHub Codespaces
- Heroku、Render、Railway等のPythonホスティングサービス
- 自社サーバへのデプロイ

### その他のホスティングサービス

**Render.com の例:**

1. `requirements.txt` を作成：

```txt
python-docx
reportlab
```

2. `render.yaml` を作成（オプション）：

```yaml
services:
  - type: web
    name: ringi-app
    env: python
    buildCommand: pip install -r requirements.txt
    startCommand: python app/main.py
```

3. Renderにリポジトリを接続してデプロイ

## 🔧 カスタマイズ方法

### 新しいテンプレートを追加する

テンプレートは `app/main.py` の `TEMPLATES` 辞書で一元管理されています。

#### 手順:

1. **`app/main.py` を開く**

2. **`TEMPLATES` 辞書に新しいテンプレートを追加**:

```python
TEMPLATES = {
    # 既存のテンプレート...

    "新テンプレートID": {
        "id": "新テンプレートID",
        "name": "新テンプレート名",
        "description": "テンプレートの説明",
        "fields": [
            {
                "id": "field_id",
                "label": "フィールド名",
                "type": "text",  # text, number, date, textarea
                "required": True,
                "placeholder": "例: ...",
                "validation": "positive_number"  # オプション
            },
            # 他のフィールド...
        ]
    }
}
```

3. **サーバを再起動**

新しいテンプレートが自動的にUIに表示されます。`ui.html` の変更は不要です。

### フィールドタイプ

| タイプ | 説明 | HTML要素 |
|--------|------|----------|
| `text` | 1行テキスト | `<input type="text">` |
| `number` | 数値 | `<input type="number">` |
| `date` | 日付 | `<input type="date">` |
| `textarea` | 複数行テキスト | `<textarea>` |

### バリデーションオプション

- `positive_number`: 正の数値のみ許可

## 🛡️ セキュリティについて

このアプリケーションには以下のセキュリティ対策が実装されています：

- **HTMLエスケープ**: ユーザー入力をHTMLに埋め込む際は必ずエスケープ処理
- **パストラバーサル対策**: ファイル名は固定またはホワイトリスト管理
- **入力検証**: クライアント側・サーバ側の両方で実施
- **CSRF対策の準備**: 認証機能追加時のためのコメント記載

**社外公開する場合は、以下の追加対策を検討してください:**
- 認証・認可機能の実装
- HTTPS通信の強制
- レート制限（DoS対策）
- CSRFトークンの実装
- セッション管理のセキュリティ強化

## 📡 APIエンドポイント一覧

| メソッド | パス | 説明 |
|---------|------|------|
| GET | `/` | UI (ui.html) を返す |
| GET | `/api/templates` | 利用可能なテンプレート一覧を取得 |
| POST | `/api/preview` | 稟議書プレビューを生成 |
| POST | `/api/export/docx` | Word文書をダウンロード |
| POST | `/api/export/pdf` | PDF文書をダウンロード |

### リクエスト例 (プレビュー生成)

```json
POST /api/preview
Content-Type: application/json

{
  "template_id": "standard",
  "form_data": {
    "title": "新規システム導入の件",
    "amount": "1000000",
    "purpose": "業務効率化のため",
    "proposer": "山田太郎",
    "department": "営業部",
    ...
  }
}
```

### レスポンス例

```json
{
  "success": true,
  "draft_html": "<div>...</div>",
  "draft_text": "稟議書のテキスト..."
}
```

## 🔄 開発時の注意事項

### テンプレート定義を変更する場合

`app/main.py` の `TEMPLATES` 辞書を変更する際は、以下の関数も影響を受ける可能性があります：

- `validate_form_data()`: バリデーションロジック
- `generate_draft_text()`: プレーンテキスト生成
- `generate_draft_html()`: HTMLプレビュー生成
- `generate_docx()`: Word生成
- `generate_pdf()`: PDF生成

変更後は必ずすべてのエクスポート形式をテストしてください。

### `main.py` と `ui.html` の同期

- `main.py` のテンプレート定義を変更した場合、`ui.html` は自動的に対応します
- APIエンドポイントのURL・パラメータ形式を変更する場合は、`ui.html` のJavaScriptも更新が必要です
- 両ファイルは常にセットで管理してください

## 🐛 トラブルシューティング

### ライブラリがインストールされていないエラー

```
Warning: python-docx not installed. Word export will be unavailable.
```

→ `pip install python-docx reportlab` を実行してください

### ポート8000が既に使用されている

→ `app/main.py` の `PORT = 8000` を別のポート番号に変更してください

### Word/PDFエクスポートが動作しない

→ ブラウザの開発者ツール（F12）でコンソールエラーを確認してください
→ サーバ側のログを確認してください（ターミナル出力）

## 📝 ライセンス

このプロジェクトは、社内利用を想定して作成されています。
外部配布や商用利用を行う場合は、使用しているライブラリのライセンスを確認してください。

## 🤝 貢献

バグ報告や機能追加のリクエストは、GitHubのIssueまでお願いします。

## 📧 サポート

質問や問題がある場合は、プロジェクトの管理者にお問い合わせください。

---

**Version**: 1.0.0
**Last Updated**: 2025-12-04
