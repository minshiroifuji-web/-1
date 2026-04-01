"""
仕入伝票フォルダ → スズケン → 26.4月分 の写真を読み取り、
仕入れ金額をまとめたExcelシートを作成するスクリプト。

使い方:
  1. Google Drive API の認証情報ファイル (credentials.json) を
     このスクリプトと同じフォルダに配置してください。
  2. 環境変数 ANTHROPIC_API_KEY を設定してください。
  3. python extract_invoice_data.py を実行してください。
"""

import io
import os
import sys
import base64
import json
from pathlib import Path

import anthropic
from google.oauth2.credentials import Credentials
from google.auth.transport.requests import Request
from google_auth_oauthlib.flow import InstalledAppFlow
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload, MediaIoBaseUpload

import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Google Drive API スコープ（読み取り＋ファイル作成）
SCOPES = [
    "https://www.googleapis.com/auth/drive.readonly",
    "https://www.googleapis.com/auth/drive.file",
]

# フォルダ階層
FOLDER_PATH = ["仕入伝票フォルダ", "スズケン", "26.4月分"]

# 出力ファイル名
OUTPUT_EXCEL = "スズケン_仕入金額_2604.xlsx"


# ─────────────────────────────────────────────
# Google Drive 認証
# ─────────────────────────────────────────────

def authenticate_drive():
    """OAuth2 で Google Drive に認証し、service オブジェクトを返す。"""
    creds = None
    token_file = Path("token.json")
    creds_file = Path("credentials.json")

    if not creds_file.exists():
        print("[エラー] credentials.json が見つかりません。")
        print("Google Cloud Console から OAuth2 認証情報をダウンロードし、")
        print("このスクリプトと同じフォルダに credentials.json として保存してください。")
        sys.exit(1)

    if token_file.exists():
        creds = Credentials.from_authorized_user_file(str(token_file), SCOPES)

    if not creds or not creds.valid:
        if creds and creds.expired and creds.refresh_token:
            creds.refresh(Request())
        else:
            flow = InstalledAppFlow.from_client_secrets_file(str(creds_file), SCOPES)
            creds = flow.run_local_server(port=0)
        token_file.write_text(creds.to_json())

    service = build("drive", "v3", credentials=creds)
    return service


# ─────────────────────────────────────────────
# フォルダ操作
# ─────────────────────────────────────────────

def find_folder(service, name: str, parent_id: str = "root") -> str | None:
    """指定した親フォルダ内で name に一致するフォルダの ID を返す。"""
    query = (
        f"name = '{name}' "
        f"and mimeType = 'application/vnd.google-apps.folder' "
        f"and '{parent_id}' in parents "
        f"and trashed = false"
    )
    result = service.files().list(
        q=query,
        fields="files(id, name)",
        pageSize=10,
    ).execute()
    files = result.get("files", [])
    if not files:
        return None
    return files[0]["id"]


def resolve_folder_path(service, path: list[str]) -> str:
    """フォルダ階層を順番にたどり、最終フォルダの ID を返す。"""
    parent_id = "root"
    for folder_name in path:
        folder_id = find_folder(service, folder_name, parent_id)
        if folder_id is None:
            print(f"[エラー] フォルダが見つかりません: '{folder_name}' (親ID: {parent_id})")
            sys.exit(1)
        print(f"  フォルダ確認: {folder_name} (ID: {folder_id})")
        parent_id = folder_id
    return parent_id


def list_images(service, folder_id: str) -> list[dict]:
    """フォルダ内の画像ファイル一覧を返す。"""
    image_mimes = [
        "image/jpeg",
        "image/png",
        "image/heic",
        "image/heif",
        "image/webp",
        "image/gif",
        "image/bmp",
        "image/tiff",
    ]
    mime_query = " or ".join(f"mimeType = '{m}'" for m in image_mimes)
    query = f"({mime_query}) and '{folder_id}' in parents and trashed = false"

    images = []
    page_token = None
    while True:
        result = service.files().list(
            q=query,
            fields="nextPageToken, files(id, name, mimeType)",
            pageSize=100,
            pageToken=page_token,
        ).execute()
        images.extend(result.get("files", []))
        page_token = result.get("nextPageToken")
        if not page_token:
            break

    return images


def download_image(service, file_id: str) -> bytes:
    """Google Drive からファイルをバイト列としてダウンロードする。"""
    request = service.files().get_media(fileId=file_id)
    buffer = io.BytesIO()
    downloader = MediaIoBaseDownload(buffer, request)
    done = False
    while not done:
        _, done = downloader.next_chunk()
    return buffer.getvalue()


# ─────────────────────────────────────────────
# Claude による OCR・データ抽出
# ─────────────────────────────────────────────

EXTRACTION_PROMPT = """
この画像はスズケンの仕入伝票です。
以下の情報を読み取り、JSON 形式のみで回答してください（説明文は不要）。

抽出する項目:
- invoice_date: 伝票日付（YYYY-MM-DD 形式、不明な場合は null）
- invoice_number: 伝票番号（文字列、不明な場合は null）
- items: 明細行の配列。各要素は下記キーを持つオブジェクト:
    - item_code: 商品コード（文字列、不明な場合は null）
    - item_name: 品名（文字列）
    - quantity: 数量（数値、不明な場合は null）
    - unit: 単位（文字列、不明な場合は null）
    - unit_price: 単価（数値、不明な場合は null）
    - amount: 金額（数値、不明な場合は null）
- subtotal: 小計（数値、不明な場合は null）
- tax: 消費税額（数値、不明な場合は null）
- total_amount: 合計金額（数値、不明な場合は null）

JSON の例:
{
  "invoice_date": "2026-04-01",
  "invoice_number": "12345",
  "items": [
    {"item_code": "ABC-001", "item_name": "薬品A", "quantity": 10, "unit": "本", "unit_price": 500, "amount": 5000}
  ],
  "subtotal": 5000,
  "tax": 500,
  "total_amount": 5500
}
"""


def extract_invoice_data(client: anthropic.Anthropic, image_bytes: bytes, mime_type: str) -> dict:
    """Claude Vision で仕入伝票データを抽出する。"""
    # HEIC/HEIF は Claude が直接対応していないため JPEG として送る試みを行う
    send_mime = mime_type
    send_bytes = image_bytes
    if mime_type in ("image/heic", "image/heif"):
        try:
            from PIL import Image
            img = Image.open(io.BytesIO(image_bytes))
            buf = io.BytesIO()
            img.convert("RGB").save(buf, format="JPEG")
            send_bytes = buf.getvalue()
            send_mime = "image/jpeg"
        except Exception:
            send_mime = "image/jpeg"  # フォールバック

    b64 = base64.standard_b64encode(send_bytes).decode("utf-8")

    message = client.messages.create(
        model="claude-opus-4-6",
        max_tokens=2048,
        messages=[
            {
                "role": "user",
                "content": [
                    {
                        "type": "image",
                        "source": {
                            "type": "base64",
                            "media_type": send_mime,
                            "data": b64,
                        },
                    },
                    {"type": "text", "text": EXTRACTION_PROMPT},
                ],
            }
        ],
    )

    raw = message.content[0].text.strip()
    # コードブロック除去
    if raw.startswith("```"):
        raw = raw.split("```")[1]
        if raw.startswith("json"):
            raw = raw[4:]
    raw = raw.strip()

    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        print(f"    [警告] JSON パース失敗。生テキスト: {raw[:200]}")
        return {}


# ─────────────────────────────────────────────
# Excel 生成
# ─────────────────────────────────────────────

HEADER_FILL = PatternFill("solid", fgColor="2E75B6")
HEADER_FONT = Font(bold=True, color="FFFFFF", name="メイリオ", size=10)
SUB_FILL = PatternFill("solid", fgColor="D6E4F0")
TOTAL_FONT = Font(bold=True, name="メイリオ", size=10)
NORMAL_FONT = Font(name="メイリオ", size=10)

THIN = Side(style="thin", color="BFBFBF")
THIN_BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)


def _cell(ws, row, col, value, font=None, fill=None, alignment=None, border=None, number_format=None):
    c = ws.cell(row=row, column=col, value=value)
    if font:
        c.font = font
    if fill:
        c.fill = fill
    if alignment:
        c.alignment = alignment
    if border:
        c.border = border
    if number_format:
        c.number_format = number_format
    return c


def create_excel(all_data: list[dict], output_path: str):
    """
    all_data: [{"file_name": str, "data": dict}, ...]
    """
    wb = openpyxl.Workbook()

    # ── サマリシート ──────────────────────────────
    ws_summary = wb.active
    ws_summary.title = "仕入金額サマリ"

    summary_headers = ["伝票ファイル名", "伝票日付", "伝票番号", "小計", "消費税", "合計金額"]
    col_widths_summary = [40, 14, 16, 14, 12, 14]

    center = Alignment(horizontal="center", vertical="center")
    right = Alignment(horizontal="right", vertical="center")
    left_align = Alignment(horizontal="left", vertical="center")

    for col, (header, width) in enumerate(zip(summary_headers, col_widths_summary), start=1):
        _cell(ws_summary, 1, col, header,
              font=HEADER_FONT, fill=HEADER_FILL, alignment=center, border=THIN_BORDER)
        ws_summary.column_dimensions[get_column_letter(col)].width = width

    ws_summary.row_dimensions[1].height = 20
    ws_summary.freeze_panes = "A2"

    grand_total = 0
    summary_row = 2

    # ── 明細シート ────────────────────────────────
    ws_detail = wb.create_sheet("明細一覧")
    detail_headers = [
        "伝票ファイル名", "伝票日付", "伝票番号",
        "商品コード", "品名", "数量", "単位", "単価", "金額"
    ]
    col_widths_detail = [40, 14, 16, 14, 30, 8, 8, 12, 14]

    for col, (header, width) in enumerate(zip(detail_headers, col_widths_detail), start=1):
        _cell(ws_detail, 1, col, header,
              font=HEADER_FONT, fill=HEADER_FILL, alignment=center, border=THIN_BORDER)
        ws_detail.column_dimensions[get_column_letter(col)].width = width

    ws_detail.row_dimensions[1].height = 20
    ws_detail.freeze_panes = "A2"
    detail_row = 2

    for entry in all_data:
        file_name = entry["file_name"]
        d = entry["data"]

        invoice_date = d.get("invoice_date") or ""
        invoice_number = d.get("invoice_number") or ""
        subtotal = d.get("subtotal")
        tax = d.get("tax")
        total = d.get("total_amount")
        items = d.get("items", [])

        # サマリ行
        row_fill = PatternFill("solid", fgColor="EBF3FB") if summary_row % 2 == 0 else None
        _cell(ws_summary, summary_row, 1, file_name,
              font=NORMAL_FONT, fill=row_fill, alignment=left_align, border=THIN_BORDER)
        _cell(ws_summary, summary_row, 2, invoice_date,
              font=NORMAL_FONT, fill=row_fill, alignment=center, border=THIN_BORDER)
        _cell(ws_summary, summary_row, 3, invoice_number,
              font=NORMAL_FONT, fill=row_fill, alignment=center, border=THIN_BORDER)
        _cell(ws_summary, summary_row, 4, subtotal,
              font=NORMAL_FONT, fill=row_fill, alignment=right, border=THIN_BORDER,
              number_format="#,##0")
        _cell(ws_summary, summary_row, 5, tax,
              font=NORMAL_FONT, fill=row_fill, alignment=right, border=THIN_BORDER,
              number_format="#,##0")
        _cell(ws_summary, summary_row, 6, total,
              font=NORMAL_FONT, fill=row_fill, alignment=right, border=THIN_BORDER,
              number_format="#,##0")
        ws_summary.row_dimensions[summary_row].height = 16
        summary_row += 1

        if total is not None:
            grand_total += total

        # 明細行
        for item in items:
            row_fill2 = PatternFill("solid", fgColor="EBF3FB") if detail_row % 2 == 0 else None
            _cell(ws_detail, detail_row, 1, file_name,
                  font=NORMAL_FONT, fill=row_fill2, alignment=left_align, border=THIN_BORDER)
            _cell(ws_detail, detail_row, 2, invoice_date,
                  font=NORMAL_FONT, fill=row_fill2, alignment=center, border=THIN_BORDER)
            _cell(ws_detail, detail_row, 3, invoice_number,
                  font=NORMAL_FONT, fill=row_fill2, alignment=center, border=THIN_BORDER)
            _cell(ws_detail, detail_row, 4, item.get("item_code"),
                  font=NORMAL_FONT, fill=row_fill2, alignment=center, border=THIN_BORDER)
            _cell(ws_detail, detail_row, 5, item.get("item_name"),
                  font=NORMAL_FONT, fill=row_fill2, alignment=left_align, border=THIN_BORDER)
            _cell(ws_detail, detail_row, 6, item.get("quantity"),
                  font=NORMAL_FONT, fill=row_fill2, alignment=right, border=THIN_BORDER,
                  number_format="#,##0.##")
            _cell(ws_detail, detail_row, 7, item.get("unit"),
                  font=NORMAL_FONT, fill=row_fill2, alignment=center, border=THIN_BORDER)
            _cell(ws_detail, detail_row, 8, item.get("unit_price"),
                  font=NORMAL_FONT, fill=row_fill2, alignment=right, border=THIN_BORDER,
                  number_format="#,##0.##")
            _cell(ws_detail, detail_row, 9, item.get("amount"),
                  font=NORMAL_FONT, fill=row_fill2, alignment=right, border=THIN_BORDER,
                  number_format="#,##0")
            ws_detail.row_dimensions[detail_row].height = 16
            detail_row += 1

    # サマリ合計行
    total_fill = PatternFill("solid", fgColor="1F4E79")
    total_font_white = Font(bold=True, color="FFFFFF", name="メイリオ", size=10)
    _cell(ws_summary, summary_row, 1, "合　計",
          font=total_font_white, fill=total_fill, alignment=center, border=THIN_BORDER)
    for c in range(2, 6):
        _cell(ws_summary, summary_row, c, "",
              font=total_font_white, fill=total_fill, border=THIN_BORDER)
    _cell(ws_summary, summary_row, 6, grand_total,
          font=total_font_white, fill=total_fill, alignment=right, border=THIN_BORDER,
          number_format="#,##0")
    ws_summary.row_dimensions[summary_row].height = 20

    # ローカル保存
    wb.save(output_path)

    # Drive アップロード用にバイト列も返す
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)

    print(f"  伝票件数: {len(all_data)} 件")
    print(f"  合計仕入金額: ¥{grand_total:,}")
    return buf.getvalue()


# ─────────────────────────────────────────────
# Google Drive へ Excel をアップロード
# ─────────────────────────────────────────────

def upload_excel_to_drive(service, file_name: str, excel_bytes: bytes, folder_id: str) -> str:
    """Excel ファイルを指定フォルダにアップロードし、ファイル ID を返す。
    同名ファイルが既に存在する場合は上書き（新バージョンに更新）する。
    """
    mime = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
    media = MediaIoBaseUpload(io.BytesIO(excel_bytes), mimetype=mime, resumable=False)

    # 既存ファイルを検索
    query = (
        f"name = '{file_name}' "
        f"and mimeType = '{mime}' "
        f"and '{folder_id}' in parents "
        f"and trashed = false"
    )
    existing = service.files().list(q=query, fields="files(id, name)").execute().get("files", [])

    if existing:
        # 既存ファイルを更新
        file_id = existing[0]["id"]
        service.files().update(
            fileId=file_id,
            media_body=media,
        ).execute()
        print(f"  既存ファイルを更新しました (ID: {file_id})")
    else:
        # 新規アップロード
        metadata = {"name": file_name, "parents": [folder_id]}
        result = service.files().create(
            body=metadata,
            media_body=media,
            fields="id",
        ).execute()
        file_id = result["id"]
        print(f"  新規アップロードしました (ID: {file_id})")

    return file_id


# ─────────────────────────────────────────────
# メイン処理
# ─────────────────────────────────────────────

def main():
    print("=== スズケン 仕入伝票 データ抽出 ===\n")

    # Anthropic クライアント
    api_key = os.environ.get("ANTHROPIC_API_KEY")
    if not api_key:
        print("[エラー] 環境変数 ANTHROPIC_API_KEY が設定されていません。")
        sys.exit(1)
    claude = anthropic.Anthropic(api_key=api_key)

    # Google Drive 認証
    print("[1/5] Google Drive に認証中...")
    service = authenticate_drive()
    print("  認証成功\n")

    # フォルダ解決
    print(f"[2/5] フォルダを探しています: {' → '.join(FOLDER_PATH)}")
    target_folder_id = resolve_folder_path(service, FOLDER_PATH)
    print(f"  対象フォルダID: {target_folder_id}\n")

    # 画像一覧取得
    print("[3/5] 画像ファイルを取得中...")
    images = list_images(service, target_folder_id)
    if not images:
        print("  [警告] 画像ファイルが見つかりませんでした。")
        sys.exit(0)
    print(f"  {len(images)} 件の画像が見つかりました\n")

    # 各画像を処理
    print("[4/5] 画像を読み取り、仕入データを抽出中...")
    all_data = []
    for i, img_file in enumerate(images, start=1):
        name = img_file["name"]
        mime = img_file["mimeType"]
        print(f"  [{i}/{len(images)}] {name} ({mime})")

        try:
            image_bytes = download_image(service, img_file["id"])
            data = extract_invoice_data(claude, image_bytes, mime)
            total = data.get("total_amount")
            print(f"    → 合計金額: ¥{total:,}" if total is not None else "    → 合計金額: 不明")
        except Exception as e:
            print(f"    [エラー] {e}")
            data = {}

        all_data.append({"file_name": name, "data": data})

    # Excel 出力（ローカル保存 + バイト列取得）
    print("\n[5/5] Excelファイルを生成・アップロード中...")
    excel_bytes = create_excel(all_data, OUTPUT_EXCEL)

    # Google Drive の同フォルダへアップロード
    file_id = upload_excel_to_drive(service, OUTPUT_EXCEL, excel_bytes, target_folder_id)
    print(f"\n[完了] Google Drive にアップロードしました")
    print(f"  保存先: {' → '.join(FOLDER_PATH)}")
    print(f"  ファイル名: {OUTPUT_EXCEL}")
    print(f"  ファイルID: {file_id}")
    print(f"  ローカルコピー: {OUTPUT_EXCEL}")


if __name__ == "__main__":
    main()
