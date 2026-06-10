# -*- coding: utf-8 -*-
"""
app.py  —  履歴書・職務経歴書 自動生成ツール（v1 / ローカル保存・一覧対応）

特徴：
- 完全クライアント完結（サーバー・Google Sheets・管理画面なし）
- 保存はブラウザ内（stlite=IndexedDB / 開発時=ファイル）。リロードしても残る
- 「保存済み一覧」から過去の入力を開いて編集・書類DL・削除できる
- JSON 書き出し/読み込みは「別PCへの移行・全体バックアップ」用
- 自己PRはルールベース生成（AIは将来のアドバイザー版で追加）

データはすべて利用者のブラウザ／PC内に保存され、外部には一切送信されません。
"""

import sys
import json
import uuid
import base64
import hashlib
from io import BytesIO
from pathlib import Path
from datetime import datetime

import streamlit as st
import streamlit.components.v1 as components

from resume_core import (
    MAX_COMPANIES,
    compress_photo_to_b64,
    make_rirekisho,
    make_shokumu,
    build_print_html,
    build_plain_text,
    docx_available,
    get_index,
    parse_birthday,
    parse_yearmonth,
    parse_period,
)

# ══════════════════════════════════════════════════════
# 保存層：レコードのリストをファイルに永続化（自動保存）
#   - stlite（ブラウザ）：/mnt を IndexedDB(IDBFS) でマウントして永続化
#       → index.html の mount() で  idbfsMountpoints: ["/mnt"]  を指定すること
#   - ローカル開発（streamlit run）：カレントの隠しファイルに保存
#   ※ stlite は Web Worker 上で動くため localStorage は使えない。よってファイル(IDBFS)方式。
#   形式: {"records": [record, ...], "current_id": <編集中ID or None>}
# ══════════════════════════════════════════════════════
_IN_PYODIDE = (sys.platform == "emscripten")
_STORE_PATH = Path("/mnt/resume_store.json") if _IN_PYODIDE else Path(".resume_store.json")


def _load_store():
    try:
        data = json.loads(_STORE_PATH.read_text(encoding="utf-8"))
        if isinstance(data, dict) and isinstance(data.get("records"), list):
            data.setdefault("current_id", None)
            return data
    except Exception:
        pass
    return {"records": [], "current_id": None}


def _save_store(store):
    try:
        _STORE_PATH.parent.mkdir(parents=True, exist_ok=True)
        _STORE_PATH.write_text(json.dumps(store, ensure_ascii=False), encoding="utf-8")
    except Exception:
        pass


def list_records():
    return _load_store().get("records", [])


def get_record(rid):
    for r in list_records():
        if r.get("id") == rid:
            return r
    return None


def upsert_record(rec):
    """idがあれば更新、なければ新規作成。保存したレコードのidを返す。"""
    store = _load_store()
    recs = store["records"]
    rec = dict(rec)
    rec["saved_at"] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    rid = rec.get("id")
    if rid:
        for i, r in enumerate(recs):
            if r.get("id") == rid:
                recs[i] = rec
                break
        else:
            recs.append(rec)
    else:
        rec["id"] = datetime.now().strftime("%Y%m%d%H%M%S") + "_" + uuid.uuid4().hex[:6]
        recs.append(rec)
    store["records"] = recs
    store["current_id"] = rec["id"]
    _save_store(store)
    return rec["id"]


def delete_record(rid):
    store = _load_store()
    store["records"] = [r for r in store["records"] if r.get("id") != rid]
    if store.get("current_id") == rid:
        store["current_id"] = None
    _save_store(store)


def get_current_id():
    return _load_store().get("current_id")


def set_current_id(rid):
    store = _load_store()
    store["current_id"] = rid
    _save_store(store)


# ══════════════════════════════════════════════════════
# プレビュー表示
# ══════════════════════════════════════════════════════
def show_preview(d):
    st.markdown(f"**【氏名】** {d.get('furigana_name','')} / {d.get('name','')}　**【性別】** {d.get('gender','')}")
    st.markdown(f"**【生年月日】** {d.get('birthday','')}（{d.get('age','')}歳）")
    st.markdown(f"**【住所】** 〒{d.get('postal','')}　{d.get('address','')}　（{d.get('furigana_address','')}）")
    st.markdown(f"**【電話】** {d.get('phone','')}　**【メール】** {d.get('email','')}")
    st.markdown(f"**【最寄り駅】** {d.get('nearest_station','')}")
    st.markdown(f"**【扶養家族】** {d.get('dependents','')}人　**【配偶者】** {d.get('spouse','')}　**【扶養義務】** {d.get('spouse_support','')}")
    st.markdown("---")
    st.markdown("**【学歴】**")
    for e in d.get("education", []):
        if e.get("content"):
            st.markdown(f"　{e.get('year','')}年{e.get('month','')}月　{e.get('content','')}")
    st.markdown("**【職歴】**")
    for c in d.get("career", []):
        if c.get("content"):
            st.markdown(f"　{c.get('year','')}年{c.get('month','')}月　{c.get('content','')}")
    st.markdown("**【免許・資格】**")
    for l in d.get("licenses", []):
        if l.get("content"):
            st.markdown(f"　{l.get('year','')}年{l.get('month','')}月　{l.get('content','')}")
    st.markdown("---")
    st.markdown("**【自己PR】**")
    st.markdown(d.get("pr", ""))
    st.markdown("**【職務要約】**")
    st.markdown(d.get("summary", ""))
    st.markdown("**【活かせるスキル】**")
    st.markdown(d.get("skills", ""))
    st.markdown("**【職務経歴】**")
    for i, c in enumerate(d.get("companies", [])):
        if not c.get("company_name"):
            continue
        st.markdown(f"**（{i+1}）{c.get('company_name','')}**　{c.get('period_start','')}〜{c.get('period_end','')}（{c.get('period_years','')}）")
        st.markdown(f"　事業内容：{c.get('business','')} ／ 資本金：{c.get('capital','')}万円 ／ 従業員数：{c.get('employees','')}名")
        st.markdown(f"　雇用形態：{c.get('employment_type','')} ／ 配属先：{c.get('department','')}")
        if c.get("job_content"):
            st.markdown(f"　業務内容：{c.get('job_content','')}")
        if c.get("achievement"):
            st.markdown(f"　実績：{c.get('achievement','')}")


def _clear_session_for_new():
    """新規作成・別レコード読込時に編集状態をリセット（nonceでウィジェットを作り直す）"""
    st.session_state["form_nonce"] = st.session_state.get("form_nonce", 0) + 1
    for key in ("draft_data", "preview_data", "photo_b64", "photo_hash", "show_preview"):
        st.session_state.pop(key, None)


# ══════════════════════════════════════════════════════
# メイン
# ══════════════════════════════════════════════════════
def main():
    st.set_page_config(page_title="履歴書・職務経歴書 作成ツール", page_icon="📄", layout="centered")

    # 起動時：前回の編集中レコードを復元
    if "store_loaded" not in st.session_state:
        cid = get_current_id()
        rec = get_record(cid) if cid else None
        if rec:
            st.session_state["editing_id"] = rec.get("id")
            st.session_state["draft_data"] = rec
            if rec.get("photo_b64"):
                st.session_state["photo_b64"] = rec["photo_b64"]
        else:
            st.session_state["editing_id"] = None
        st.session_state["store_loaded"] = True

    st.session_state.setdefault("form_nonce", 0)
    st.session_state.setdefault("editing_id", None)
    nonce = st.session_state["form_nonce"]

    def k(name):
        return f"{name}_{nonce}"

    st.title("📄 履歴書・職務経歴書 作成ツール")
    st.caption("バージョン: v1.2（本人希望・通勤時間・日付自動／Word・コピー出力対応）")

    # ── プレビュー（確認＆出力）画面 ──────────────
    if st.session_state.get("show_preview") and st.session_state.get("preview_data"):
        d = st.session_state["preview_data"]
        st.subheader("📋 内容の確認・書類の出力")
        if st.button("✏️ 編集に戻る"):
            st.session_state["show_preview"] = False
            st.rerun()

        tab_word, tab_text = st.tabs(["📄 Wordで出力", "📋 コピー用テキスト"])

        with tab_word:
            if not docx_available():
                st.warning("この環境では Word(.docx) 出力が使えません。「📋 コピー用テキスト」をご利用ください。")
            else:
                col_r, col_s = st.columns(2)
                err = False
                try:
                    col_r.download_button(
                        "⬇️ 履歴書（.docx）", data=make_rirekisho(d),
                        file_name=f"履歴書_{d.get('name','')}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True)
                except FileNotFoundError:
                    err = True; col_r.error("❌ 履歴書テンプレートが見つかりません（同梱を確認）。")
                except Exception:
                    err = True; col_r.error("❌ 履歴書の生成に失敗しました。")
                try:
                    col_s.download_button(
                        "⬇️ 職務経歴書（.docx）", data=make_shokumu(d),
                        file_name=f"職務経歴書_{d.get('name','')}.docx",
                        mime="application/vnd.openxmlformats-officedocument.wordprocessingml.document",
                        use_container_width=True)
                except FileNotFoundError:
                    err = True; col_s.error("❌ 職務経歴書テンプレートが見つかりません（同梱を確認）。")
                except Exception:
                    err = True; col_s.error("❌ 職務経歴書の生成に失敗しました。")
                if err:
                    st.info("うまくいかない場合は「📋 コピー用テキスト」でも出力できます。")

        with tab_text:
            st.caption("下のテキストをコピーして、メールやWordなどに貼り付けられます。")
            try:
                st.text_area("コピー用テキスト", value=build_plain_text(d), height=400, label_visibility="collapsed")
            except Exception:
                st.error("テキスト生成に失敗しました。")

        st.markdown("---")
        st.caption("内容を確認後、上記から履歴書・職務経歴書を出力できます。")
        import re as _re
        from datetime import datetime as _dt
        _ename = str(d.get("name", "")).strip()
        _ename = _re.sub(r'[\\/:*?"<>|\s]', "", _ename)
        if not _ename:
            _ename = "無題"
        _efname = f"{_dt.now().strftime('%Y%m%d')}_{_ename}.json"
        st.download_button(
            "📥 このデータをJSONで書き出し",
            data=json.dumps(d, ensure_ascii=False, indent=2).encode("utf-8"),
            file_name=_efname, mime="application/json", use_container_width=True,
        )

        st.markdown("---")
        st.caption("入力内容のプレビュー")
        show_preview(d)
        st.stop()

    # ── 保存済み一覧 ─────────────────────────────────
    records = list_records()
    with st.expander(f"📚 保存済みの履歴書（{len(records)}件）", expanded=bool(records)):
        if st.button("＋ 新規作成（空のフォーム）", use_container_width=True):
            _clear_session_for_new()
            st.session_state["editing_id"] = None
            set_current_id(None)
            st.rerun()
        if not records:
            st.caption("まだ保存がありません。入力して「💾 保存」を押すとここに追加されます。")
        for r in reversed(records):
            rid = r.get("id")
            is_editing = (rid == st.session_state.get("editing_id"))
            label = (r.get("name") or "（無題）") + ("　← 編集中" if is_editing else "")
            st.markdown(f"**{label}**　<span style='color:gray'>{r.get('saved_at','')}</span>", unsafe_allow_html=True)
            c1, c2 = st.columns(2)
            if c1.button("✏️ 開いて編集", key=f"open_{rid}", use_container_width=True):
                _clear_session_for_new()
                st.session_state["editing_id"] = rid
                st.session_state["draft_data"] = r
                if r.get("photo_b64"):
                    st.session_state["photo_b64"] = r["photo_b64"]
                set_current_id(rid)
                st.rerun()
            if c2.button("🗑️ 削除", key=f"del_{rid}", use_container_width=True):
                delete_record(rid)
                if is_editing:
                    _clear_session_for_new()
                    st.session_state["editing_id"] = None
                st.rerun()
            st.divider()

    # ── JSON読み込み（求職者から届いたデータの取り込み） ───────────
    with st.expander("📥 求職者から届いたJSONを読み込む", expanded=False):
        st.caption("求職者の方が入力・書き出したJSONファイルを読み込むと、一覧に追加して管理できます。")
        up = st.file_uploader("JSONファイルを選択", type=["json"], key=k("json_uploader"))
        if up is not None:
            try:
                loaded = json.loads(up.read().decode("utf-8"))
                if isinstance(loaded, dict):
                    new_id = upsert_record(loaded)
                    _clear_session_for_new()
                    st.session_state["editing_id"] = new_id
                    st.session_state["draft_data"] = get_record(new_id)
                    if loaded.get("photo_b64"):
                        st.session_state["photo_b64"] = loaded["photo_b64"]
                    st.success("✅ 取り込みました。")
                    st.rerun()
                else:
                    st.error("❌ 対応していないJSON形式です。")
            except Exception:
                st.error("❌ JSONの読み込みに失敗しました。")

    st.info("🔒 入力内容はあなたのブラウザ／PC内にのみ保存され、外部に送信されることはありません。")

    _prev = st.session_state.get("draft_data", {})

    # ── 証明写真（フォーム外：即時プレビュー） ────────────
    st.subheader("📷 証明写真")
    photo_file = st.file_uploader("証明写真をアップロード（jpg/png）", type=["jpg", "jpeg", "png"], key=k("photo_uploader"))
    if photo_file is not None:
        photo_bytes = photo_file.getvalue()
        h = hashlib.md5(photo_bytes).hexdigest()
        if st.session_state.get("photo_hash") != h:
            if len(photo_bytes) > 5 * 1024 * 1024:
                st.error("❌ 画像が5MBを超えています。5MB以下にしてください。")
            else:
                b64 = compress_photo_to_b64(photo_bytes)
                if b64:
                    st.session_state["photo_b64"] = b64
                    st.session_state["photo_hash"] = h
                else:
                    st.error("❌ 写真の処理に失敗しました。別の画像でお試しください。")
    if st.session_state.get("photo_b64"):
        st.image(BytesIO(base64.b64decode(st.session_state["photo_b64"])), width=120, caption="登録中の写真")

    YEAR_OPTIONS = [""] + [str(y) for y in range(datetime.now().year, 1959, -1)]
    MONTH_OPTIONS = [""] + [str(m) for m in range(1, 13)]

    # ── 入力フォーム ─────────────────────────────────
    with st.form(k("resume_form")):
        st.subheader("① 氏名")
        furigana_name = st.text_input("ふりがな", value=_prev.get("furigana_name", ""), key=k("furigana_name"), placeholder="やまだ たろう")
        name = st.text_input("氏名 *", value=_prev.get("name", ""), key=k("name"), placeholder="山田 太郎")
        GENDER_OPT = ["", "男", "女"]
        gender = st.selectbox("性別", GENDER_OPT, index=get_index(GENDER_OPT, _prev.get("gender", "")), key=k("gender"))

        st.subheader("② 生年月日")
        bd1, bd2, bd3 = st.columns(3)
        BD_YEAR = [""] + [str(y) for y in range(datetime.now().year - 15, 1919, -1)]
        BD_MON = [""] + [str(m) for m in range(1, 13)]
        BD_DAY = [""] + [str(x) for x in range(1, 32)]
        _by, _bm, _bd = parse_birthday(_prev.get("birthday", ""))
        bd_y = bd1.selectbox("年", BD_YEAR, index=get_index(BD_YEAR, _by), key=k("bd_y"))
        bd_m = bd2.selectbox("月", BD_MON, index=get_index(BD_MON, _bm), key=k("bd_m"))
        bd_d = bd3.selectbox("日", BD_DAY, index=get_index(BD_DAY, _bd), key=k("bd_d"))
        birthday = f"{bd_y}年{bd_m}月{bd_d}日" if bd_y and bd_m and bd_d else ""
        age = ""
        if bd_y and bd_m and bd_d:
            try:
                today = datetime.now()
                born = datetime(int(bd_y), int(bd_m), int(bd_d))
                age = str(today.year - born.year - ((today.month, today.day) < (born.month, born.day)))
                st.caption(f"年齢：{age}歳（自動計算）")
            except Exception:
                age = ""

        st.subheader("③ 住所")
        postal = st.text_input("郵便番号", value=_prev.get("postal", ""), key=k("postal"), placeholder="123-4567")
        address = st.text_area("住所", value=_prev.get("address", ""), key=k("address"), placeholder="東京都新宿区〇〇1-2-3", height=68)
        furigana_address = st.text_input("住所ふりがな", value=_prev.get("furigana_address", ""), key=k("furigana_address"), placeholder="とうきょうとしんじゅくく〇〇")

        st.subheader("④ 連絡先")
        phone = st.text_input("電話番号", value=_prev.get("phone", ""), key=k("phone"), placeholder="090-1234-5678")
        email = st.text_input("メールアドレス", value=_prev.get("email", ""), key=k("email"), placeholder="example@email.com")

        st.subheader("⑤ 学歴（高校から・西暦）")
        education = []
        _pe = _prev.get("education", [])
        hh = st.columns([1, 1, 4]); hh[0].markdown("**年**"); hh[1].markdown("**月**"); hh[2].markdown("**内容**")
        for i in range(6):
            c1, c2, c3 = st.columns([1, 1, 4])
            p = _pe[i] if i < len(_pe) else {}
            y = c1.selectbox("年", YEAR_OPTIONS, index=get_index(YEAR_OPTIONS, p.get("year", "")), key=k(f"edu_y{i}"), label_visibility="collapsed")
            m = c2.selectbox("月", MONTH_OPTIONS, index=get_index(MONTH_OPTIONS, p.get("month", "")), key=k(f"edu_m{i}"), label_visibility="collapsed")
            c = c3.text_input("内容", value=p.get("content", ""), key=k(f"edu_c{i}"), placeholder="〇〇高等学校 卒業", label_visibility="collapsed")
            education.append({"year": y, "month": m, "content": c})

        st.subheader("⑥ 職歴")
        career = []
        _pc = _prev.get("career", [])
        hh = st.columns([1, 1, 4]); hh[0].markdown("**年**"); hh[1].markdown("**月**"); hh[2].markdown("**内容**")
        for i in range(8):
            c1, c2, c3 = st.columns([1, 1, 4])
            p = _pc[i] if i < len(_pc) else {}
            y = c1.selectbox("年", YEAR_OPTIONS, index=get_index(YEAR_OPTIONS, p.get("year", "")), key=k(f"car_y{i}"), label_visibility="collapsed")
            m = c2.selectbox("月", MONTH_OPTIONS, index=get_index(MONTH_OPTIONS, p.get("month", "")), key=k(f"car_m{i}"), label_visibility="collapsed")
            c = c3.text_input("内容", value=p.get("content", ""), key=k(f"car_c{i}"), placeholder="〇〇株式会社 入社", label_visibility="collapsed")
            career.append({"year": y, "month": m, "content": c})

        st.subheader("⑦ 免許・資格")
        licenses = []
        _pl = _prev.get("licenses", [])
        hh = st.columns([1, 1, 4]); hh[0].markdown("**年**"); hh[1].markdown("**月**"); hh[2].markdown("**内容**")
        for i in range(5):
            c1, c2, c3 = st.columns([1, 1, 4])
            p = _pl[i] if i < len(_pl) else {}
            y = c1.selectbox("年", YEAR_OPTIONS, index=get_index(YEAR_OPTIONS, p.get("year", "")), key=k(f"lic_y{i}"), label_visibility="collapsed")
            m = c2.selectbox("月", MONTH_OPTIONS, index=get_index(MONTH_OPTIONS, p.get("month", "")), key=k(f"lic_m{i}"), label_visibility="collapsed")
            c = c3.text_input("内容", value=p.get("content", ""), key=k(f"lic_c{i}"), placeholder="普通自動車第一種運転免許 取得", label_visibility="collapsed")
            licenses.append({"year": y, "month": m, "content": c})

        st.subheader("⑧ 自己PR")
        pr = st.text_area("自己PR *", value=_prev.get("pr", ""), key=k("pr"), height=200, placeholder="コミュニケーションを大切にし、チームで目標達成することを意識してきました。")

        st.subheader("⑨ 最寄り駅・通勤時間・家族")
        nearest_station = st.text_input("最寄り駅（線名＋駅名）", value=_prev.get("nearest_station", ""), key=k("nearest_station"), placeholder="〇〇線 〇〇駅")
        ct1, ct2 = st.columns(2)
        commute_h = ct1.text_input("通勤時間（時間）", value=_prev.get("commute_h", ""), key=k("commute_h"), placeholder="1")
        commute_m = ct2.text_input("通勤時間（分）", value=_prev.get("commute_m", ""), key=k("commute_m"), placeholder="30")
        f1, f2, f3 = st.columns(3)
        dependents = f1.text_input("扶養家族（人数）", value=_prev.get("dependents", ""), key=k("dependents"), placeholder="0")
        SPOUSE_OPT = ["無", "有"]
        spouse = f2.selectbox("配偶者", SPOUSE_OPT, index=get_index(SPOUSE_OPT, _prev.get("spouse", "無")), key=k("spouse"))
        spouse_support = f3.selectbox("配偶者の扶養義務", SPOUSE_OPT, index=get_index(SPOUSE_OPT, _prev.get("spouse_support", "無")), key=k("spouse_support"))

        st.subheader("⑩ 本人希望記入欄")
        hope = st.text_area(
            "本人希望（給料・職種・勤務時間・勤務地などの希望。特になければ「貴社の規定に従います」）",
            value=_prev.get("hope", ""), key=k("hope"), height=80, placeholder="貴社の規定に従います。",
        )

        st.markdown("---")
        st.header("📋 職務経歴書")
        summary = st.text_area("職務要約 *", value=_prev.get("summary", ""), key=k("summary"), height=120, placeholder="〇〇業界で△年間の経験を持ちます。")
        skills = st.text_area("活かせるスキル", value=_prev.get("skills", ""), key=k("skills"), height=100, placeholder="・〇〇スキル\n・△△の経験")

        st.subheader(f"職務経歴（最大{MAX_COMPANIES}社）")
        companies = []
        _pco = _prev.get("companies", [])
        for i in range(MAX_COMPANIES):
            p = _pco[i] if i < len(_pco) else {}
            with st.expander(f"（{i+1}）会社情報", expanded=(i == 0)):
                cname = st.text_input("会社名", value=p.get("company_name", ""), key=k(f"cn{i}"), placeholder="〇〇株式会社")
                st.caption("入社年月")
                s1, s2 = st.columns(2)
                _psy, _psm = parse_yearmonth(p.get("period_start", ""))
                ps_y = s1.selectbox("入社年", YEAR_OPTIONS, index=get_index(YEAR_OPTIONS, _psy), key=k(f"ps_y{i}"), label_visibility="collapsed")
                ps_m = s2.selectbox("入社月", MONTH_OPTIONS, index=get_index(MONTH_OPTIONS, _psm), key=k(f"ps_m{i}"), label_visibility="collapsed")
                ps = f"{ps_y}年{ps_m}月" if ps_y and ps_m else ""
                st.caption("退社年月（在籍中は空欄）")
                e1, e2 = st.columns(2)
                _pend = p.get("period_end", "")
                _pey, _pem = parse_yearmonth(_pend) if _pend != "現在" else ("", "")
                pe_y = e1.selectbox("退社年", YEAR_OPTIONS, index=get_index(YEAR_OPTIONS, _pey), key=k(f"pe_y{i}"), label_visibility="collapsed")
                pe_m = e2.selectbox("退社月", MONTH_OPTIONS, index=get_index(MONTH_OPTIONS, _pem), key=k(f"pe_m{i}"), label_visibility="collapsed")
                pe = f"{pe_y}年{pe_m}月" if pe_y and pe_m else "現在"
                st.caption("在籍期間")
                y1, y2 = st.columns(2)
                TY = [""] + [str(n) for n in range(0, 51)]
                TM = [""] + [str(n) for n in range(0, 12)]
                _tyy, _tym = parse_period(p.get("period_years", ""))
                py_y = y1.selectbox("○年", TY, index=get_index(TY, _tyy), key=k(f"py_y{i}"))
                py_m = y2.selectbox("○ヶ月", TM, index=get_index(TM, _tym), key=k(f"py_m{i}"))
                py = "".join([f"{py_y}年" if py_y else "", f"{py_m}ヶ月" if py_m else ""])
                biz = st.text_input("事業内容", value=p.get("business", ""), key=k(f"biz{i}"), placeholder="〇〇の製造・販売")
                m1, m2 = st.columns(2)
                cap = m1.text_input("資本金（万円）", value=p.get("capital", ""), key=k(f"cap{i}"), placeholder="5000")
                emp = m2.text_input("従業員数（名）", value=p.get("employees", ""), key=k(f"emp{i}"), placeholder="200")
                ET = ["正社員", "契約社員", "アルバイト", "派遣", "その他"]
                etype = st.selectbox("雇用形態", ET, index=get_index(ET, p.get("employment_type", "正社員")), key=k(f"et{i}"))
                dept = st.text_input("配属先", value=p.get("department", ""), key=k(f"dept{i}"), placeholder="営業部 第一課")
                jc = st.text_area("業務内容", value=p.get("job_content", ""), key=k(f"jc{i}"), height=100, placeholder="・〇〇を担当")
                ach = st.text_area("実績", value=p.get("achievement", ""), key=k(f"ach{i}"), height=80, placeholder="・処理時間を約20%短縮")
                companies.append({
                    "company_name": cname, "period_start": ps, "period_end": pe, "period_years": py,
                    "business": biz, "capital": cap, "employees": emp, "employment_type": etype,
                    "department": dept, "job_content": jc, "achievement": ach,
                })

        st.markdown("---")
        cc1, cc2 = st.columns(2)
        saved = cc1.form_submit_button("💾 保存（一覧に追加）", use_container_width=True)
        submitted = cc2.form_submit_button("📋 確認して書類を作成", type="primary", use_container_width=True)

    # ── 入力値をまとめる ─────────────────────────────
    def collect():
        return {
            "id": st.session_state.get("editing_id"),
            "name": name, "furigana_name": furigana_name, "gender": gender,
            "birthday": birthday, "age": age,
            "postal": postal, "address": address, "furigana_address": furigana_address,
            "phone": phone, "email": email,
            "education": education, "career": career, "licenses": licenses,
            "pr": pr, "nearest_station": nearest_station,
            "commute_h": commute_h, "commute_m": commute_m, "hope": hope,
            "dependents": dependents, "spouse": spouse, "spouse_support": spouse_support,
            "summary": summary, "skills": skills, "companies": companies,
            "photo_b64": st.session_state.get("photo_b64", _prev.get("photo_b64", "")),
        }

    # 保存（一覧に追加/更新）
    if saved:
        rec = collect()
        new_id = upsert_record(rec)
        st.session_state["editing_id"] = new_id
        st.session_state["draft_data"] = get_record(new_id)
        st.success("✅ 保存しました（ブラウザ内・一覧に反映）。")
        st.rerun()

    # 確認＆書類作成
    if submitted:
        errors = []
        if not name.strip():
            errors.append("氏名を入力してください。")
        if not pr.strip():
            errors.append("自己PRを入力してください。")
        if not summary.strip():
            errors.append("職務要約を入力してください。")
        import re as _re
        if email.strip() and not _re.match(r'^[^@\s]+@[^@\s]+\.[^@\s]+$', email.strip()):
            errors.append("メールアドレスの形式が正しくありません。")
        if phone.strip():
            if not all(ch.isdigit() or ch == "-" for ch in phone.strip()):
                errors.append("電話番号は数字とハイフンのみで入力してください。")
            elif not (10 <= len(phone.strip().replace("-", "")) <= 11):
                errors.append("電話番号は10〜11桁で入力してください。")

        rec = collect()
        new_id = upsert_record(rec)          # 確認時にも自動保存
        st.session_state["editing_id"] = new_id
        st.session_state["draft_data"] = get_record(new_id)

        if errors:
            for e in errors:
                st.error(f"❌ {e}")
        else:
            st.session_state["preview_data"] = get_record(new_id)
            st.session_state["show_preview"] = True
            st.rerun()


if __name__ == "__main__":
    main()
