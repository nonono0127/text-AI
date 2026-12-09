#!/usr/bin/env python3
"""
所見生成ツール - Streamlit版

使い方:
    streamlit run streamlit_app.py
"""

import base64
import io
import os
import re
import secrets
import smtplib
import ssl
import sys
import time

import anthropic
import openpyxl
from openpyxl.styles import Alignment
import streamlit as st

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from templates import TEMPLATES

SHOKEN = TEMPLATES["shoken"]
SOGOTEKI = TEMPLATES["sogoteki"]


def send_otp_email(to_email: str, otp: str) -> None:
    smtp_email = st.secrets["SMTP_EMAIL"]
    smtp_password = st.secrets["SMTP_PASSWORD"]
    subject = "所見生成ツール ワンタイムパスワード"
    body = f"ワンタイムパスワード: {otp}\n\n有効期限は10分です。"
    message = f"Subject: {subject}\nTo: {to_email}\n\n{body}"
    context = ssl.create_default_context()
    with smtplib.SMTP_SSL("smtp.gmail.com", 465, context=context) as server:
        server.login(smtp_email, smtp_password)
        server.sendmail(smtp_email, to_email, message.encode("utf-8"))


def auth_screen() -> bool:
    if st.session_state.get("authenticated"):
        return True

    st.title("所見生成ツール")
    allowed_emails = list(st.secrets.get("ALLOWED_EMAILS", []))

    if st.session_state.get("otp_sent"):
        st.info(f"{st.session_state.otp_email} にワンタイムパスワードを送信しました。")
        otp_input = st.text_input("ワンタイムパスワード（6桁）")
        col1, col2 = st.columns(2)
        with col1:
            if st.button("確認", use_container_width=True):
                if time.time() > st.session_state.otp_expiry:
                    st.error("有効期限が切れました。もう一度メールアドレスを入力してください。")
                    st.session_state.otp_sent = False
                    st.rerun()
                elif otp_input == st.session_state.otp_code:
                    st.session_state.authenticated = True
                    st.rerun()
                else:
                    st.error("パスワードが正しくありません。")
        with col2:
            if st.button("メールアドレスを変更", use_container_width=True):
                st.session_state.otp_sent = False
                st.rerun()
    else:
        email = st.text_input("メールアドレス")
        if st.button("送信", use_container_width=True):
            if email in allowed_emails:
                otp = str(secrets.randbelow(900000) + 100000)
                try:
                    send_otp_email(email, otp)
                    st.session_state.otp_code = otp
                    st.session_state.otp_email = email
                    st.session_state.otp_expiry = time.time() + 600
                    st.session_state.otp_sent = True
                    st.rerun()
                except Exception as e:
                    st.error(f"メール送信に失敗しました: {e}")
            else:
                st.error("このメールアドレスは登録されていません。")
    return False


def _load_workbook_from_bytes(file_bytes: bytes, filename: str):
    """バイト列からWorksheetを返す（xls/xlsx両対応）"""
    ext = os.path.splitext(filename)[1].lower()
    if ext == ".xlsx":
        wb = openpyxl.load_workbook(io.BytesIO(file_bytes))
        return wb, wb.active
    elif ext == ".xls":
        try:
            import xlrd
        except ImportError:
            st.error(".xlsファイルには xlrd が必要です: pip install xlrd>=2.0.1")
            return None, None
        xls = xlrd.open_workbook(file_contents=file_bytes)
        xsh = xls.sheet_by_index(0)
        wb = openpyxl.Workbook()
        ws = wb.active
        for r in range(xsh.nrows):
            for c in range(xsh.ncols):
                ws.cell(r + 1, c + 1, xsh.cell(r, c).value)
        return wb, ws
    else:
        st.error("xlsx または xls 形式のファイルを選択してください。")
        return None, None


def read_excel_from_bytes(file_bytes: bytes, filename: str, start_row: int):
    """Excelバイト列を読み込んで通知表所見用の行データリストを返す"""
    wb, ws = _load_workbook_from_bytes(file_bytes, filename)
    if wb is None:
        return None, None, []

    rows_data = []
    for r in range(start_row, ws.max_row + 1):
        grade = ws.cell(r, 1).value
        activities = ws.cell(r, 2).value
        subject = ws.cell(r, 3).value
        target_len = ws.cell(r, 4).value
        existing_e = ws.cell(r, 5).value
        if grade or activities or subject:
            rows_data.append({
                "row_idx": r,
                "grade": str(grade or "3年生"),
                "activities": str(activities or ""),
                "subject_learning": str(subject or ""),
                "target_length": str(target_len or "170字"),
                "existing_e": existing_e,
            })
    return wb, ws, rows_data


def read_sogoteki_excel(file_bytes: bytes, filename: str, start_row: int):
    """Excelバイト列を読み込んで総合的な学習用の行データリストを返す"""
    wb, ws = _load_workbook_from_bytes(file_bytes, filename)
    if wb is None:
        return None, None, []

    rows_data = []
    for r in range(start_row, ws.max_row + 1):
        grade = ws.cell(r, 1).value
        research = ws.cell(r, 2).value
        experience = ws.cell(r, 3).value
        target_len = ws.cell(r, 4).value
        existing_e = ws.cell(r, 5).value
        if grade or research or experience:
            rows_data.append({
                "row_idx": r,
                "grade": str(grade or "6年生"),
                "research_content": str(research or ""),
                "experience": str(experience or ""),
                "target_length": str(target_len or "90字"),
                "existing_e": existing_e,
            })
    return wb, ws, rows_data


def calc_length_range(target_length_str: str) -> tuple[int, int]:
    """'170字' → (155, 185) のように目標文字数から±15の範囲を返す"""
    m = re.search(r'\d+', str(target_length_str))
    target = int(m.group()) if m else 170
    return target - 15, target + 15


def call_api(client: anthropic.Anthropic, row: dict) -> str:
    """Claude APIを呼び出して通知表所見文を生成して返す"""
    min_len, max_len = calc_length_range(row["target_length"])
    system_prompt = SHOKEN["system_prompt"].format(
        target_length=row["target_length"],
        min_length=min_len,
        max_length=max_len,
    )
    user_prompt = SHOKEN["user_prompt_template"].format(
        grade=row["grade"],
        activities=row["activities"],
        subject_learning=row["subject_learning"],
        target_length=row["target_length"],
        min_length=min_len,
        max_length=max_len,
    )
    generated = []
    with client.messages.stream(
        model="claude-opus-4-6",
        max_tokens=600,
        system=system_prompt,
        messages=[{"role": "user", "content": user_prompt}],
    ) as stream:
        for text in stream.text_stream:
            generated.append(text)
    return "".join(generated).strip()


def call_sogoteki_api(client: anthropic.Anthropic, row: dict) -> str:
    """Claude APIを呼び出して総合的な学習の所見文を生成して返す"""
    min_len, max_len = calc_length_range(row["target_length"])
    system_prompt = SOGOTEKI["system_prompt"].format(
        min_length=min_len,
        max_length=max_len,
    )
    user_prompt = SOGOTEKI["user_prompt_template"].format(
        grade=row["grade"],
        research_content=row["research_content"],
        experience=row["experience"],
        min_length=min_len,
        max_length=max_len,
    )
    generated = []
    with client.messages.stream(
        model="claude-opus-4-6",
        max_tokens=600,
        system=system_prompt,
        messages=[{"role": "user", "content": user_prompt}],
    ) as stream:
        for text in stream.text_stream:
            generated.append(text)
    return "".join(generated).strip()


def _run_generation(client, uploaded_file, start_row, overwrite, read_fn, api_fn, out_col=5):
    """共通の生成・ダウンロード処理"""
    file_bytes = uploaded_file.read()
    wb, ws, rows_data = read_fn(file_bytes, uploaded_file.name, start_row)
    if wb is None:
        return

    total = len(rows_data)
    if total == 0:
        st.warning("処理対象の行が見つかりませんでした。A〜D列にデータが入力されているか確認してください。")
        return

    st.info(f"処理対象: {total} 行")

    progress_bar = st.progress(0)
    status_text = st.empty()
    log_area = st.empty()
    log_lines = []
    ok = skip = err = 0

    for i, row in enumerate(rows_data):
        ridx = row["row_idx"]
        if row["existing_e"] and not overwrite:
            log_lines.append(f"行{ridx}: スキップ（E列に既存データあり）")
            skip += 1
        else:
            status_text.text(f"行{ridx} を処理中... ({i + 1}/{total})")
            log_lines.append(f"行{ridx}: 生成中...")
            log_area.text("\n".join(log_lines[-20:]))
            try:
                text = api_fn(client, row)
                ws.cell(ridx, out_col, text).alignment = Alignment(wrap_text=True)
                log_lines.append(f"行{ridx}: 完了 ({len(text)}字)")
                ok += 1
            except anthropic.AuthenticationError:
                st.error("APIキーが無効です。")
                return
            except Exception as e:
                log_lines.append(f"行{ridx}: エラー - {e}")
                err += 1
        progress_bar.progress((i + 1) / total)
        log_area.text("\n".join(log_lines[-20:]))

    status_text.empty()
    log_area.text("\n".join(log_lines))

    summary = f"完了: {ok}件生成 / {skip}件スキップ / {err}件エラー"
    if err == 0:
        st.success(summary)
    else:
        st.warning(summary)

    out_buf = io.BytesIO()
    wb.save(out_buf)
    out_buf.seek(0)
    base_name = os.path.splitext(uploaded_file.name)[0]
    st.download_button(
        label="📥 生成済みExcelをダウンロード",
        data=out_buf,
        file_name=base_name + "_生成済み.xlsx",
        mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        use_container_width=True,
        type="primary",
    )


_SCAN_MIME = {".jpg": "image/jpeg", ".jpeg": "image/jpeg", ".png": "image/png", ".webp": "image/webp"}


def _api_call_with_retry(fn, max_retries: int = 4):
    """レート制限(429)時に指数バックオフでリトライする"""
    for attempt in range(max_retries):
        try:
            return fn()
        except anthropic.RateLimitError:
            if attempt < max_retries - 1:
                wait = 2 ** (attempt + 1)  # 2→4→8→16秒
                time.sleep(wait)
            else:
                raise


def ocr_image_with_claude(client: anthropic.Anthropic, image_bytes: bytes, media_type: str) -> str:
    """Claude Vision APIで画像からテキストを読み取る（レート制限時リトライ付き）"""
    img_b64 = base64.standard_b64encode(image_bytes).decode()
    try:
        def _call():
            return client.messages.create(
                model="claude-opus-4-6",
                max_tokens=800,
                messages=[{"role": "user", "content": [
                    {"type": "image", "source": {"type": "base64", "media_type": media_type, "data": img_b64}},
                    {"type": "text", "text": (
                        "この画像に書かれているテキストをすべて読み取り、そのまま出力してください。"
                        "読み取れない・不鮮明な場合は「読み取れませんでした」とだけ返してください。"
                        "余計な説明や前置きは不要です。"
                    )},
                ]}]
            )
        response = _api_call_with_retry(_call)
        return response.content[0].text.strip()
    except anthropic.RateLimitError:
        return "APIエラー（レート制限）"
    except Exception:
        return "読み取れませんでした"


def call_sogoteki_from_ocr(client: anthropic.Anthropic, ocr_text: str, grade: str, target_length: str) -> str:
    """OCRテキストから総合的な学習の所見を生成（レート制限時リトライ付き）"""
    min_len, max_len = calc_length_range(target_length)
    system_prompt = SOGOTEKI["system_prompt"].format(min_length=min_len, max_length=max_len)
    user_prompt = (
        f"以下は{grade}の児童の総合的な学習の記録です。\n\n"
        f"記録内容:\n{ocr_text}\n\n"
        f"この記録をもとに{grade}の総合的な学習の所見を書いてください。\n"
        f"文字数は必ず{min_len}〜{max_len}字の範囲に収めてください。\n"
        "所見文のみを出力してください（説明や前置きは不要です）。"
    )

    def _call():
        generated = []
        with client.messages.stream(
            model="claude-opus-4-6",
            max_tokens=600,
            system=system_prompt,
            messages=[{"role": "user", "content": user_prompt}],
        ) as stream:
            for text in stream.text_stream:
                generated.append(text)
        return "".join(generated).strip()

    return _api_call_with_retry(_call)


def _save_scan_excel(results: list[tuple[str, str, str]]) -> io.BytesIO:
    """(ファイル名, 読み取ったこと, 所見) のリストをExcelに書き出してBytesIOで返す"""
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "所見"
    ws.cell(1, 1, "ファイル名")
    ws.cell(1, 2, "読み取ったこと")
    ws.cell(1, 3, "所見")
    wrap = Alignment(wrap_text=True)
    for r, (fname, ocr, shoken) in enumerate(results, 2):
        ws.cell(r, 1, fname)
        ws.cell(r, 2, ocr).alignment = wrap
        ws.cell(r, 3, shoken).alignment = wrap
    ws.column_dimensions["A"].width = 25
    ws.column_dimensions["B"].width = 55
    ws.column_dimensions["C"].width = 50
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def _tab_sogoteki_scan(client: anthropic.Anthropic):
    """総合的な学習スキャン入力タブ"""

    # ── ① 画像から一括生成 ──────────────────────────────
    st.subheader("① スキャン画像から一括生成")
    st.caption("jpg / png 形式のスキャン画像を複数選択してアップロードしてください（手書き・印刷どちらも対応）。")

    col1, col2 = st.columns(2)
    with col1:
        scan_grade = st.text_input("学年", value="6年生", key="scan_grade")
    with col2:
        scan_length = st.text_input("文字数目安", value="90字", key="scan_length")

    scan_images = st.file_uploader(
        "スキャン画像をアップロード（複数選択可）",
        type=["jpg", "jpeg", "png"],
        accept_multiple_files=True,
        key="scan_images",
    )
    if scan_images:
        st.info(f"{len(scan_images)} 枚選択中")

    if st.button("OCR・所見生成を開始", type="primary",
                 disabled=not scan_images, key="scan_start_btn",
                 use_container_width=True):
        total = len(scan_images)
        progress = st.progress(0)
        status = st.empty()
        log_area = st.empty()
        log_lines: list[str] = []
        results: list[tuple[str, str, str]] = []

        for i, img in enumerate(scan_images):
            ext = os.path.splitext(img.name)[1].lower()
            media_type = _SCAN_MIME.get(ext, "image/jpeg")
            status.text(f"OCR中: {img.name}  ({i + 1}/{total})")
            log_lines.append(f"{i + 1}. {img.name}: OCR中...")
            log_area.text("\n".join(log_lines[-20:]))

            ocr_text = ocr_image_with_claude(client, img.read(), media_type)

            if ocr_text in ("読み取れませんでした", "APIエラー（レート制限）"):
                log_lines[-1] = f"{i + 1}. {img.name}: {ocr_text}"
                results.append((img.name, ocr_text, ""))
            else:
                log_lines[-1] = f"{i + 1}. {img.name}: OCR完了、所見生成中..."
                log_area.text("\n".join(log_lines[-20:]))
                try:
                    shoken = call_sogoteki_from_ocr(client, ocr_text, scan_grade, scan_length)
                    log_lines[-1] = f"{i + 1}. {img.name}: 完了 ({len(shoken)}字)"
                    results.append((img.name, ocr_text, shoken))
                except anthropic.AuthenticationError:
                    st.error("APIキーが無効です。")
                    return
                except anthropic.RateLimitError:
                    log_lines[-1] = f"{i + 1}. {img.name}: APIエラー（レート制限）"
                    results.append((img.name, ocr_text, ""))
                except Exception as e:
                    log_lines[-1] = f"{i + 1}. {img.name}: 所見生成エラー - {e}"
                    results.append((img.name, ocr_text, ""))

            progress.progress((i + 1) / total)
            log_area.text("\n".join(log_lines[-20:]))
            if i < total - 1:
                time.sleep(1)  # レート制限対策

        status.empty()
        ok = sum(1 for _, _, s in results if s)
        ng = sum(1 for _, o, _ in results if o == "読み取れませんでした")
        api_err = sum(1 for _, o, _ in results if "APIエラー" in o)
        msg = f"完了: {ok}件生成 / {ng}件読み取り不可"
        if api_err:
            msg += f" / {api_err}件APIエラー（B列を手入力→再アップロードで再生成できます）"
        else:
            msg += "（Excelで確認・修正できます）"
        if api_err:
            st.warning(msg)
        else:
            st.success(msg)

        st.download_button(
            "📥 生成済みExcelをダウンロード",
            data=_save_scan_excel(results),
            file_name="総合的な学習_所見.xlsx",
            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
            use_container_width=True,
            type="primary",
        )

    st.divider()

    # ── ② 修正後のExcelを再アップロードして再生成 ──────────
    st.subheader("② 修正後のExcelを再アップロードして再生成")
    st.caption(
        "「読み取れませんでした」の**B列（読み取ったこと）**を手入力で修正したExcelをアップロードすると、"
        "**C列（所見）が空欄の行だけ**再生成します。"
    )

    re_excel = st.file_uploader(
        "修正済みExcelをアップロード（xlsx）",
        type=["xlsx"],
        key="scan_reupload",
    )
    col1, col2 = st.columns(2)
    with col1:
        re_grade = st.text_input("学年", value="6年生", key="scan_re_grade")
    with col2:
        re_length = st.text_input("文字数目安", value="90字", key="scan_re_length")

    if st.button("所見を再生成", type="secondary",
                 disabled=not re_excel, key="scan_reupload_btn",
                 use_container_width=True):
        wb = openpyxl.load_workbook(io.BytesIO(re_excel.read()))
        ws = wb.active
        to_process = [
            r for r in range(2, ws.max_row + 1)
            if ws.cell(r, 2).value
            and str(ws.cell(r, 2).value).strip() not in ("", "読み取れませんでした")
            and not ws.cell(r, 3).value
        ]

        if not to_process:
            st.info("再生成が必要な行がありません（C列が空の行がないか、B列がすべて「読み取れませんでした」です）。")
        else:
            total = len(to_process)
            st.info(f"再生成対象: {total} 行")
            progress = st.progress(0)
            status = st.empty()
            ok = err = 0
            for i, r in enumerate(to_process):
                ocr = str(ws.cell(r, 2).value).strip()
                status.text(f"行{r} 処理中... ({i + 1}/{total})")
                try:
                    shoken = call_sogoteki_from_ocr(client, ocr, re_grade, re_length)
                    ws.cell(r, 3, shoken).alignment = Alignment(wrap_text=True)
                    ok += 1
                except anthropic.AuthenticationError:
                    st.error("APIキーが無効です。")
                    return
                except Exception:
                    err += 1
                progress.progress((i + 1) / total)

            status.empty()
            st.success(f"完了: {ok}件再生成 / {err}件エラー")

            out_buf = io.BytesIO()
            wb.save(out_buf)
            out_buf.seek(0)
            base = os.path.splitext(re_excel.name)[0]
            st.download_button(
                "📥 更新済みExcelをダウンロード",
                data=out_buf,
                file_name=base + "_再生成.xlsx",
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
                type="primary",
            )


def _tab_shoken(client, api_key):
    """通知表所見タブの内容"""
    with st.expander("📋 入力Excelの列構成", expanded=False):
        st.markdown("""
| 列 | 内容 | 例 |
|---|---|---|
| **A列** | 学年 | 3年生 |
| **B列** | 係・委員会・行事での様子 | 給食係として毎日丁寧に… |
| **C列** | 学習面での様子 | 算数の授業では… |
| **D列** | 文字数目安 | 170字 |
| **E列** | ★生成された所見が書き込まれます | （自動入力） |

1行目はヘッダー行にして、2行目から児童データを入力してください。
        """)

    uploaded_file = st.file_uploader(
        "Excelファイルをアップロード",
        type=["xlsx", "xls"],
        key="shoken_upload",
    )
    col1, col2 = st.columns(2)
    with col1:
        start_row = st.number_input("開始行", min_value=1, value=2, step=1,
                                    help="1行目がヘッダーの場合は2", key="shoken_start")
    with col2:
        overwrite = st.checkbox("E列の既存データも上書きする", value=False, key="shoken_overwrite")

    st.divider()

    generate_btn = st.button(
        "所見を生成する",
        type="primary",
        disabled=(uploaded_file is None or not api_key),
        use_container_width=True,
        key="shoken_btn",
    )
    if uploaded_file is None:
        st.info("Excelファイルをアップロードしてください。")
        return
    if not generate_btn:
        return
    _run_generation(client, uploaded_file, start_row, overwrite,
                    read_fn=read_excel_from_bytes, api_fn=call_api)


def _tab_sogoteki(client, api_key):
    """総合的な学習タブの内容"""
    mode = st.radio(
        "生成方法",
        ["📷 スキャン画像から生成", "📊 Excelから生成"],
        horizontal=True,
        key="sogoteki_mode",
    )

    st.divider()

    if mode == "📷 スキャン画像から生成":
        _tab_sogoteki_scan(client)
    else:
        with st.expander("📋 入力Excelの列構成", expanded=False):
            st.markdown("""
| 列 | 内容 | 例 |
|---|---|---|
| **A列** | 学年 | 6年生 |
| **B列** | 調べた内容（時代・場所） | 室町時代の建造物、鹿苑寺 |
| **C列** | 体験・気づき・まとめ方 | 金閣が輝く姿に感動した、新聞にまとめた |
| **D列** | 文字数目安 | 90字 |
| **E列** | ★生成された所見が書き込まれます | （自動入力） |

1行目はヘッダー行にして、2行目から児童データを入力してください。
            """)

        uploaded_file = st.file_uploader(
            "Excelファイルをアップロード",
            type=["xlsx", "xls"],
            key="sogoteki_upload",
        )
        col1, col2 = st.columns(2)
        with col1:
            start_row = st.number_input("開始行", min_value=1, value=2, step=1,
                                        help="1行目がヘッダーの場合は2", key="sogoteki_start")
        with col2:
            overwrite = st.checkbox("E列の既存データも上書きする", value=False, key="sogoteki_overwrite")

        st.divider()

        generate_btn = st.button(
            "所見を生成する",
            type="primary",
            disabled=(uploaded_file is None or not api_key),
            use_container_width=True,
            key="sogoteki_btn",
        )
        if uploaded_file is None:
            st.info("Excelファイルをアップロードしてください。")
            return
        if not generate_btn:
            return
        _run_generation(client, uploaded_file, start_row, overwrite,
                        read_fn=read_sogoteki_excel, api_fn=call_sogoteki_api)


def main():
    st.set_page_config(page_title="所見生成ツール", page_icon="📝", layout="centered")

    if not auth_screen():
        return

    api_key = st.secrets.get("ANTHROPIC_API_KEY", os.environ.get("ANTHROPIC_API_KEY", ""))
    if not api_key:
        st.error("APIキーが設定されていません。管理者に連絡してください。")
        return

    try:
        client = anthropic.Anthropic(api_key=api_key)
    except Exception as e:
        st.error(f"APIクライアントの初期化に失敗しました: {e}")
        return

    st.title("📝 所見生成ツール")

    tab1, tab2 = st.tabs(["通知表の所見", "総合的な学習"])

    with tab1:
        _tab_shoken(client, api_key)

    with tab2:
        _tab_sogoteki(client, api_key)


if __name__ == "__main__":
    main()
