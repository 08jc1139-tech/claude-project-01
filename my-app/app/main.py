#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
稟議書・決裁文書ドラフト生成アプリ - Webサーバ
=================================================
このファイルは、稟議書生成アプリケーションのバックエンドサーバです。
- ui.html を配信
- 稟議書のプレビュー生成API
- Word/PDF形式でのエクスポートAPI
を提供します。

実行方法: python app/main.py
アクセス先: http://localhost:8000/
"""

import http.server
import socketserver
import json
import urllib.parse
import io
import os
import sys
from datetime import datetime
from pathlib import Path
import html
import traceback

# Word生成用ライブラリ (python-docx)
try:
    from docx import Document
    from docx.shared import Pt, Inches, RGBColor
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    DOCX_AVAILABLE = True
except ImportError:
    DOCX_AVAILABLE = False
    print("Warning: python-docx not installed. Word export will be unavailable.")
    print("Install with: pip install python-docx")

# PDF生成用ライブラリ (reportlab)
try:
    from reportlab.lib.pagesizes import A4
    from reportlab.lib.units import mm
    from reportlab.pdfgen import canvas
    from reportlab.pdfbase import pdfmetrics
    from reportlab.pdfbase.ttfonts import TTFont
    from reportlab.lib.styles import getSampleStyleSheet, ParagraphStyle
    from reportlab.platypus import SimpleDocTemplate, Paragraph, Spacer, Table, TableStyle
    from reportlab.lib import colors
    PDF_AVAILABLE = True
except ImportError:
    PDF_AVAILABLE = False
    print("Warning: reportlab not installed. PDF export will be unavailable.")
    print("Install with: pip install reportlab")

# ポート設定
PORT = 8000

# ========================================
# テンプレート定義（一元管理）
# ========================================
# 注: このテンプレート定義を変更する際は、ui.html のフォーム生成ロジックと
#     ドキュメント生成ロジックを必ず同時に更新してください。

TEMPLATES = {
    "standard": {
        "id": "standard",
        "name": "通常稟議",
        "description": "一般的な稟議書フォーマット",
        "fields": [
            {
                "id": "title",
                "label": "件名",
                "type": "text",
                "required": True,
                "placeholder": "例: 新規システム導入の件"
            },
            {
                "id": "amount",
                "label": "金額（円）",
                "type": "number",
                "required": True,
                "placeholder": "例: 1000000",
                "validation": "positive_number"
            },
            {
                "id": "purpose",
                "label": "目的",
                "type": "textarea",
                "required": True,
                "placeholder": "この稟議の目的を記載してください"
            },
            {
                "id": "background",
                "label": "背景・経緯",
                "type": "textarea",
                "required": True,
                "placeholder": "この稟議を提出するに至った背景や経緯"
            },
            {
                "id": "proposer",
                "label": "起案者名",
                "type": "text",
                "required": True,
                "placeholder": "例: 山田太郎"
            },
            {
                "id": "department",
                "label": "所属部門",
                "type": "text",
                "required": True,
                "placeholder": "例: 営業部"
            },
            {
                "id": "vendor",
                "label": "取引先",
                "type": "text",
                "required": False,
                "placeholder": "例: 株式会社〇〇"
            },
            {
                "id": "start_date",
                "label": "実施期間（開始）",
                "type": "date",
                "required": False
            },
            {
                "id": "end_date",
                "label": "実施期間（終了）",
                "type": "date",
                "required": False
            },
            {
                "id": "related_project",
                "label": "関連プロジェクト",
                "type": "text",
                "required": False,
                "placeholder": "例: プロジェクトA"
            },
            {
                "id": "approval_route",
                "label": "承認ルート",
                "type": "text",
                "required": True,
                "placeholder": "例: 課長→部長→役員"
            },
            {
                "id": "breakdown",
                "label": "金額内訳",
                "type": "textarea",
                "required": False,
                "placeholder": "費用の詳細な内訳を記載"
            },
            {
                "id": "expected_effect",
                "label": "期待される効果",
                "type": "textarea",
                "required": False,
                "placeholder": "この稟議が承認された場合の効果"
            },
            {
                "id": "risks",
                "label": "リスク・懸念事項",
                "type": "textarea",
                "required": False,
                "placeholder": "想定されるリスクや懸念事項"
            },
            {
                "id": "attachments",
                "label": "関連資料一覧",
                "type": "textarea",
                "required": False,
                "placeholder": "添付資料や参考資料のリスト"
            }
        ]
    },
    "contract": {
        "id": "contract",
        "name": "契約稟議",
        "description": "契約締結用の稟議書フォーマット",
        "fields": [
            {
                "id": "title",
                "label": "件名",
                "type": "text",
                "required": True,
                "placeholder": "例: 〇〇社との業務委託契約締結の件"
            },
            {
                "id": "amount",
                "label": "契約金額（円）",
                "type": "number",
                "required": True,
                "placeholder": "例: 5000000"
            },
            {
                "id": "contract_type",
                "label": "契約種別",
                "type": "text",
                "required": True,
                "placeholder": "例: 業務委託契約、ライセンス契約など"
            },
            {
                "id": "counterparty",
                "label": "契約相手先",
                "type": "text",
                "required": True,
                "placeholder": "例: 株式会社〇〇"
            },
            {
                "id": "purpose",
                "label": "契約目的",
                "type": "textarea",
                "required": True,
                "placeholder": "契約を締結する目的"
            },
            {
                "id": "contract_period_start",
                "label": "契約期間（開始）",
                "type": "date",
                "required": True
            },
            {
                "id": "contract_period_end",
                "label": "契約期間（終了）",
                "type": "date",
                "required": True
            },
            {
                "id": "auto_renewal",
                "label": "自動更新",
                "type": "text",
                "required": False,
                "placeholder": "例: あり/なし"
            },
            {
                "id": "proposer",
                "label": "起案者名",
                "type": "text",
                "required": True,
                "placeholder": "例: 山田太郎"
            },
            {
                "id": "department",
                "label": "所属部門",
                "type": "text",
                "required": True,
                "placeholder": "例: 法務部"
            },
            {
                "id": "approval_route",
                "label": "承認ルート",
                "type": "text",
                "required": True,
                "placeholder": "例: 課長→部長→法務部長→役員"
            },
            {
                "id": "payment_terms",
                "label": "支払条件",
                "type": "textarea",
                "required": False,
                "placeholder": "支払時期、方法など"
            },
            {
                "id": "special_clauses",
                "label": "特記事項",
                "type": "textarea",
                "required": False,
                "placeholder": "契約上の重要な条項や特記事項"
            },
            {
                "id": "risks",
                "label": "リスク・懸念事項",
                "type": "textarea",
                "required": False,
                "placeholder": "契約に伴うリスク"
            }
        ]
    },
    "investment": {
        "id": "investment",
        "name": "設備投資稟議",
        "description": "設備投資用の稟議書フォーマット",
        "fields": [
            {
                "id": "title",
                "label": "件名",
                "type": "text",
                "required": True,
                "placeholder": "例: 製造設備更新の件"
            },
            {
                "id": "amount",
                "label": "投資金額（円）",
                "type": "number",
                "required": True,
                "placeholder": "例: 10000000"
            },
            {
                "id": "investment_category",
                "label": "投資区分",
                "type": "text",
                "required": True,
                "placeholder": "例: 設備更新、新規導入、維持保守など"
            },
            {
                "id": "target_asset",
                "label": "投資対象資産",
                "type": "text",
                "required": True,
                "placeholder": "例: 製造ライン設備、サーバ機器など"
            },
            {
                "id": "purpose",
                "label": "投資目的",
                "type": "textarea",
                "required": True,
                "placeholder": "投資の目的と必要性"
            },
            {
                "id": "background",
                "label": "背景",
                "type": "textarea",
                "required": True,
                "placeholder": "投資が必要となった背景"
            },
            {
                "id": "proposer",
                "label": "起案者名",
                "type": "text",
                "required": True,
                "placeholder": "例: 山田太郎"
            },
            {
                "id": "department",
                "label": "所属部門",
                "type": "text",
                "required": True,
                "placeholder": "例: 製造部"
            },
            {
                "id": "vendor",
                "label": "調達先",
                "type": "text",
                "required": False,
                "placeholder": "例: 株式会社〇〇"
            },
            {
                "id": "installation_date",
                "label": "設置予定日",
                "type": "date",
                "required": False
            },
            {
                "id": "depreciation_period",
                "label": "減価償却期間（年）",
                "type": "number",
                "required": False,
                "placeholder": "例: 5"
            },
            {
                "id": "approval_route",
                "label": "承認ルート",
                "type": "text",
                "required": True,
                "placeholder": "例: 課長→部長→経営企画部長→役員"
            },
            {
                "id": "breakdown",
                "label": "投資内訳",
                "type": "textarea",
                "required": False,
                "placeholder": "費用の詳細内訳"
            },
            {
                "id": "roi",
                "label": "投資回収計画・ROI",
                "type": "textarea",
                "required": False,
                "placeholder": "投資効果と回収見込み"
            },
            {
                "id": "alternatives",
                "label": "代替案検討",
                "type": "textarea",
                "required": False,
                "placeholder": "他の選択肢との比較"
            },
            {
                "id": "risks",
                "label": "リスク・懸念事項",
                "type": "textarea",
                "required": False,
                "placeholder": "想定されるリスク"
            }
        ]
    }
}


# ========================================
# バリデーション関数
# ========================================

def validate_field(field_def, value):
    """
    フィールド定義に基づいて値を検証

    Args:
        field_def: フィールド定義辞書
        value: 検証する値

    Returns:
        (is_valid, error_message) のタプル
    """
    field_id = field_def.get("id", "unknown")
    field_label = field_def.get("label", field_id)

    # 必須チェック
    if field_def.get("required", False):
        if not value or (isinstance(value, str) and value.strip() == ""):
            return False, f"「{field_label}」は必須項目です。"

    # 値が空の場合は、必須でなければOK
    if not value or (isinstance(value, str) and value.strip() == ""):
        return True, None

    # 型とバリデーション
    field_type = field_def.get("type", "text")
    validation = field_def.get("validation", None)

    if field_type == "number":
        try:
            num_value = float(value)
            if validation == "positive_number" and num_value <= 0:
                return False, f"「{field_label}」は正の数値を入力してください。"
        except (ValueError, TypeError):
            return False, f"「{field_label}」は数値を入力してください。"

    return True, None


def validate_form_data(template_id, form_data):
    """
    フォームデータ全体を検証

    Args:
        template_id: テンプレートID
        form_data: 入力データ辞書

    Returns:
        (is_valid, errors) のタプル。errors は {field_id: error_message} の辞書
    """
    if template_id not in TEMPLATES:
        return False, {"_general": f"テンプレート '{template_id}' が見つかりません。"}

    template = TEMPLATES[template_id]
    errors = {}

    for field_def in template["fields"]:
        field_id = field_def["id"]
        value = form_data.get(field_id, "")

        is_valid, error_msg = validate_field(field_def, value)
        if not is_valid:
            errors[field_id] = error_msg

    return len(errors) == 0, errors


# ========================================
# 稟議書ドラフト生成
# ========================================

def format_currency(amount):
    """金額をカンマ区切りでフォーマット"""
    try:
        num = float(amount)
        return f"{int(num):,}"
    except (ValueError, TypeError):
        return str(amount)


def escape_html_text(text):
    """HTMLエスケープ処理（XSS対策）"""
    if text is None:
        return ""
    return html.escape(str(text))


def generate_draft_text(template_id, form_data):
    """
    稟議書のドラフトテキストを生成

    Args:
        template_id: テンプレートID
        form_data: 入力データ辞書

    Returns:
        稟議書のテキスト（プレーン）
    """
    if template_id not in TEMPLATES:
        raise ValueError(f"テンプレート '{template_id}' が見つかりません。")

    template = TEMPLATES[template_id]
    lines = []

    # ヘッダー
    lines.append("=" * 60)
    lines.append(f"【{template['name']}】")
    lines.append("=" * 60)
    lines.append("")

    # 日付
    lines.append(f"起案日: {datetime.now().strftime('%Y年%m月%d日')}")
    lines.append("")

    # 各フィールドの値を出力
    for field_def in template["fields"]:
        field_id = field_def["id"]
        label = field_def["label"]
        value = form_data.get(field_id, "")

        if not value:
            continue

        # 金額フィールドはカンマ区切り
        if field_def.get("type") == "number" and "金額" in label:
            try:
                value = format_currency(value) + " 円"
            except:
                pass

        # 複数行フィールドの処理
        if field_def.get("type") == "textarea":
            lines.append(f"■ {label}")
            lines.append(str(value))
            lines.append("")
        else:
            lines.append(f"■ {label}: {value}")

    lines.append("")
    lines.append("=" * 60)
    lines.append("以上")
    lines.append("=" * 60)

    return "\n".join(lines)


def generate_draft_html(template_id, form_data):
    """
    稟議書のドラフトHTMLを生成（プレビュー表示用）

    Args:
        template_id: テンプレートID
        form_data: 入力データ辞書

    Returns:
        稟議書のHTML
    """
    if template_id not in TEMPLATES:
        raise ValueError(f"テンプレート '{template_id}' が見つかりません。")

    template = TEMPLATES[template_id]
    lines = []

    # スタイル付きヘッダー
    lines.append('<div style="border-bottom: 3px solid #333; padding-bottom: 10px; margin-bottom: 20px;">')
    lines.append(f'<h2 style="margin: 0; color: #333;">【{escape_html_text(template["name"])}】</h2>')
    lines.append('</div>')

    # 日付
    lines.append(f'<p style="color: #666; margin-bottom: 20px;">起案日: {datetime.now().strftime("%Y年%m月%d日")}</p>')

    # 各フィールドの値を出力
    for field_def in template["fields"]:
        field_id = field_def["id"]
        label = field_def["label"]
        value = form_data.get(field_id, "")

        if not value:
            continue

        # 金額フィールドはカンマ区切り
        if field_def.get("type") == "number" and "金額" in label:
            try:
                value = format_currency(value) + " 円"
            except:
                pass

        # エスケープ処理
        safe_label = escape_html_text(label)
        safe_value = escape_html_text(value)

        # 改行を<br>に変換
        safe_value = safe_value.replace('\n', '<br>')

        # 複数行フィールドの処理
        if field_def.get("type") == "textarea":
            lines.append(f'<div style="margin-bottom: 15px;">')
            lines.append(f'<h3 style="color: #0066cc; font-size: 16px; margin-bottom: 5px;">■ {safe_label}</h3>')
            lines.append(f'<p style="margin: 0; padding-left: 10px; line-height: 1.6;">{safe_value}</p>')
            lines.append('</div>')
        else:
            lines.append(f'<p style="margin-bottom: 10px;"><strong>■ {safe_label}:</strong> {safe_value}</p>')

    lines.append('<div style="border-top: 2px solid #333; margin-top: 30px; padding-top: 10px; text-align: center;">')
    lines.append('<p style="margin: 0;">以上</p>')
    lines.append('</div>')

    return "\n".join(lines)


# ========================================
# Word文書生成
# ========================================

def generate_docx(template_id, form_data):
    """
    Word文書（.docx）を生成

    Args:
        template_id: テンプレートID
        form_data: 入力データ辞書

    Returns:
        BytesIOオブジェクト（Wordファイルのバイナリデータ）
    """
    if not DOCX_AVAILABLE:
        raise RuntimeError("python-docx がインストールされていません。")

    if template_id not in TEMPLATES:
        raise ValueError(f"テンプレート '{template_id}' が見つかりません。")

    template = TEMPLATES[template_id]
    doc = Document()

    # タイトル
    title = doc.add_heading(f"【{template['name']}】", level=1)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # 日付
    date_paragraph = doc.add_paragraph()
    date_paragraph.add_run(f"起案日: {datetime.now().strftime('%Y年%m月%d日')}")
    date_paragraph.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    doc.add_paragraph()  # 空行

    # 各フィールド
    for field_def in template["fields"]:
        field_id = field_def["id"]
        label = field_def["label"]
        value = form_data.get(field_id, "")

        if not value:
            continue

        # 金額フィールドはカンマ区切り
        if field_def.get("type") == "number" and "金額" in label:
            try:
                value = format_currency(value) + " 円"
            except:
                pass

        # 複数行フィールド
        if field_def.get("type") == "textarea":
            heading = doc.add_heading(f"■ {label}", level=2)
            content_para = doc.add_paragraph(str(value))
        else:
            para = doc.add_paragraph()
            para.add_run(f"■ {label}: ").bold = True
            para.add_run(str(value))

    # フッター
    doc.add_paragraph()
    footer = doc.add_paragraph("以上")
    footer.alignment = WD_ALIGN_PARAGRAPH.CENTER

    # BytesIOに保存
    output = io.BytesIO()
    doc.save(output)
    output.seek(0)

    return output


# ========================================
# PDF生成
# ========================================

def generate_pdf(template_id, form_data):
    """
    PDF文書を生成

    Args:
        template_id: テンプレートID
        form_data: 入力データ辞書

    Returns:
        BytesIOオブジェクト（PDFファイルのバイナリデータ）
    """
    if not PDF_AVAILABLE:
        raise RuntimeError("reportlab がインストールされていません。")

    if template_id not in TEMPLATES:
        raise ValueError(f"テンプレート '{template_id}' が見つかりません。")

    template = TEMPLATES[template_id]
    output = io.BytesIO()

    # PDF生成（SimpleDocTemplateを使用）
    doc = SimpleDocTemplate(output, pagesize=A4,
                           leftMargin=20*mm, rightMargin=20*mm,
                           topMargin=20*mm, bottomMargin=20*mm)

    story = []
    styles = getSampleStyleSheet()

    # タイトルスタイル
    title_style = ParagraphStyle(
        'CustomTitle',
        parent=styles['Heading1'],
        fontSize=18,
        textColor=colors.HexColor('#333333'),
        spaceAfter=20,
        alignment=1  # Center
    )

    # 見出しスタイル
    heading_style = ParagraphStyle(
        'CustomHeading',
        parent=styles['Heading2'],
        fontSize=14,
        textColor=colors.HexColor('#0066cc'),
        spaceAfter=10
    )

    # 本文スタイル
    body_style = ParagraphStyle(
        'CustomBody',
        parent=styles['BodyText'],
        fontSize=11,
        spaceAfter=15
    )

    # タイトル
    story.append(Paragraph(f"【{template['name']}】", title_style))
    story.append(Spacer(1, 10*mm))

    # 日付
    date_text = f"起案日: {datetime.now().strftime('%Y年%m月%d日')}"
    story.append(Paragraph(date_text, body_style))
    story.append(Spacer(1, 5*mm))

    # 各フィールド
    for field_def in template["fields"]:
        field_id = field_def["id"]
        label = field_def["label"]
        value = form_data.get(field_id, "")

        if not value:
            continue

        # 金額フィールドはカンマ区切り
        if field_def.get("type") == "number" and "金額" in label:
            try:
                value = format_currency(value) + " 円"
            except:
                pass

        # XMLエスケープ（Paragraphで必要）
        safe_value = str(value).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')
        safe_value = safe_value.replace('\n', '<br/>')

        # 複数行フィールド
        if field_def.get("type") == "textarea":
            story.append(Paragraph(f"■ {label}", heading_style))
            story.append(Paragraph(safe_value, body_style))
        else:
            story.append(Paragraph(f"<b>■ {label}:</b> {safe_value}", body_style))

    # フッター
    story.append(Spacer(1, 10*mm))
    story.append(Paragraph("以上", title_style))

    # ビルド
    doc.build(story)
    output.seek(0)

    return output


# ========================================
# HTTPリクエストハンドラ
# ========================================

class RingiServerHandler(http.server.SimpleHTTPRequestHandler):
    """
    稟議書生成アプリのHTTPリクエストハンドラ
    """

    def log_message(self, format, *args):
        """アクセスログ"""
        sys.stderr.write(f"[{self.log_date_time_string()}] {format % args}\n")

    def send_json_response(self, data, status=200):
        """JSON レスポンスを送信"""
        self.send_response(status)
        self.send_header("Content-Type", "application/json; charset=utf-8")
        self.send_header("Access-Control-Allow-Origin", "*")  # CORS対応（開発用）
        self.end_headers()
        self.wfile.write(json.dumps(data, ensure_ascii=False).encode('utf-8'))

    def send_error_response(self, message, status=400, details=None):
        """エラーレスポンスを送信"""
        error_data = {
            "success": False,
            "error": message
        }
        if details:
            error_data["details"] = details
        self.send_json_response(error_data, status)

    def send_file_response(self, file_data, filename, content_type):
        """ファイルダウンロードレスポンスを送信"""
        self.send_response(200)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Disposition", f'attachment; filename="{urllib.parse.quote(filename)}"')
        self.send_header("Access-Control-Allow-Origin", "*")
        self.end_headers()
        self.wfile.write(file_data.read())

    def do_GET(self):
        """GETリクエストの処理"""

        # ルートパス: ui.html を返す
        if self.path == "/" or self.path == "/index.html":
            try:
                ui_path = Path(__file__).parent / "ui.html"
                with open(ui_path, "rb") as f:
                    content = f.read()
                self.send_response(200)
                self.send_header("Content-Type", "text/html; charset=utf-8")
                self.end_headers()
                self.wfile.write(content)
            except FileNotFoundError:
                self.send_error(404, "ui.html not found")
            return

        # テンプレート一覧API
        if self.path == "/api/templates":
            templates_list = [
                {
                    "id": t_id,
                    "name": t_data["name"],
                    "description": t_data["description"],
                    "fields": t_data["fields"]
                }
                for t_id, t_data in TEMPLATES.items()
            ]
            self.send_json_response({
                "success": True,
                "templates": templates_list
            })
            return

        # その他のGETリクエストは404
        self.send_error(404, "Not Found")

    def do_POST(self):
        """POSTリクエストの処理"""

        try:
            # リクエストボディを読み取り
            content_length = int(self.headers.get('Content-Length', 0))
            body = self.rfile.read(content_length)

            # JSONパース
            try:
                request_data = json.loads(body.decode('utf-8'))
            except json.JSONDecodeError:
                self.send_error_response("Invalid JSON format", 400)
                return

            template_id = request_data.get("template_id", "")
            form_data = request_data.get("form_data", {})

            if not template_id:
                self.send_error_response("template_id is required", 400)
                return

            # バリデーション
            is_valid, errors = validate_form_data(template_id, form_data)
            if not is_valid:
                self.send_error_response("Validation failed", 400, errors)
                return

            # プレビュー生成API
            if self.path == "/api/preview":
                try:
                    draft_html = generate_draft_html(template_id, form_data)
                    draft_text = generate_draft_text(template_id, form_data)

                    self.send_json_response({
                        "success": True,
                        "draft_html": draft_html,
                        "draft_text": draft_text
                    })
                except Exception as e:
                    traceback.print_exc()
                    self.send_error_response(f"Draft generation failed: {str(e)}", 500)
                return

            # Word エクスポートAPI
            if self.path == "/api/export/docx":
                try:
                    if not DOCX_AVAILABLE:
                        self.send_error_response("Word export is not available. Install python-docx.", 503)
                        return

                    docx_file = generate_docx(template_id, form_data)
                    filename = f"ringi_{template_id}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.docx"

                    self.send_file_response(
                        docx_file,
                        filename,
                        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
                    )
                except Exception as e:
                    traceback.print_exc()
                    self.send_error_response(f"Word export failed: {str(e)}", 500)
                return

            # PDF エクスポートAPI
            if self.path == "/api/export/pdf":
                try:
                    if not PDF_AVAILABLE:
                        self.send_error_response("PDF export is not available. Install reportlab.", 503)
                        return

                    pdf_file = generate_pdf(template_id, form_data)
                    filename = f"ringi_{template_id}_{datetime.now().strftime('%Y%m%d_%H%M%S')}.pdf"

                    self.send_file_response(
                        pdf_file,
                        filename,
                        "application/pdf"
                    )
                except Exception as e:
                    traceback.print_exc()
                    self.send_error_response(f"PDF export failed: {str(e)}", 500)
                return

            # 未定義のエンドポイント
            self.send_error(404, "API endpoint not found")

        except Exception as e:
            traceback.print_exc()
            self.send_error_response(f"Internal server error: {str(e)}", 500)

    def do_OPTIONS(self):
        """CORS プリフライトリクエスト対応"""
        self.send_response(200)
        self.send_header("Access-Control-Allow-Origin", "*")
        self.send_header("Access-Control-Allow-Methods", "GET, POST, OPTIONS")
        self.send_header("Access-Control-Allow-Headers", "Content-Type")
        self.end_headers()


# ========================================
# サーバ起動
# ========================================

def main():
    """メイン処理：Webサーバを起動"""

    # カレントディレクトリを app/ に設定
    os.chdir(Path(__file__).parent)

    print("=" * 60)
    print("稟議書・決裁文書ドラフト生成アプリ - Webサーバ")
    print("=" * 60)
    print(f"Starting server on port {PORT}...")
    print(f"Access URL: http://localhost:{PORT}/")
    print("")
    print("依存ライブラリの状態:")
    print(f"  - python-docx (Word export): {'OK' if DOCX_AVAILABLE else 'NOT INSTALLED'}")
    print(f"  - reportlab (PDF export): {'OK' if PDF_AVAILABLE else 'NOT INSTALLED'}")
    print("")
    if not DOCX_AVAILABLE or not PDF_AVAILABLE:
        print("推奨: 以下のコマンドでライブラリをインストールしてください")
        print("  pip install python-docx reportlab")
        print("")
    print("Press Ctrl+C to stop the server.")
    print("=" * 60)

    with socketserver.TCPServer(("", PORT), RingiServerHandler) as httpd:
        try:
            httpd.serve_forever()
        except KeyboardInterrupt:
            print("\nServer stopped.")


if __name__ == "__main__":
    main()
