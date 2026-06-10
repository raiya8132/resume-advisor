# -*- coding: utf-8 -*-
"""
resume_core.py  —  履歴書・職務経歴書 生成エンジン（Streamlit非依存）

UI に依存しない純粋ロジック。"型" の心臓部。

【堅牢化方針】
python-docx と Pillow は環境によっては読み込めない（特にブラウザ/Pyodide）。
そのため、これらは「使う関数の中で遅延import」する。importやdocx生成に失敗しても
アプリ全体は落ちない。Word出力が使えない環境でも、以下は標準ライブラリだけで必ず動く：
- build_print_html : 履歴書＋職務経歴書の印刷/PDF保存用HTML
- build_plain_text : コピー用プレーンテキスト
"""

import re
import html
import base64
from io import BytesIO
from pathlib import Path
from datetime import datetime

# テンプレートはこのファイルと同じ場所に置く（stlite Web版・desktop版とも同梱）
BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_FILE = BASE_DIR / "rirekisho_template.docx"
SHOKUMU_TEMPLATE = BASE_DIR / "shokumu_template.docx"
MAX_COMPANIES = 5


# ══════════════════════════════════════════════════════
# 環境チェック（docx/PILが使えるか）
# ══════════════════════════════════════════════════════
def docx_available():
    """python-docx と Pillow が読み込めるか（=Word出力が可能か）。"""
    try:
        import docx  # noqa
        from PIL import Image  # noqa
        return True
    except Exception:
        return False


# ── 写真圧縮（Pillow。失敗時は無圧縮Base64にフォールバック） ──
def compress_photo_to_b64(photo_bytes):
    """写真を3:4トリミング＆圧縮してBase64を返す（30,000文字未満目標）。
    PillowがなければそのままBase64化（HTML埋め込み用）。最終的に失敗で空文字。"""
    try:
        from PIL import Image
        img = Image.open(BytesIO(photo_bytes)).convert("RGB")
        w, h = img.size
        target_ratio = 3 / 4
        current_ratio = w / h
        if current_ratio > target_ratio:
            new_w = int(h * target_ratio)
            left = (w - new_w) // 2
            img = img.crop((left, 0, left + new_w, h))
        else:
            new_h = int(w / target_ratio)
            top = (h - new_h) // 2
            img = img.crop((0, top, w, top + new_h))
        for size in [(240, 320), (180, 240), (150, 200), (120, 160)]:
            for quality in [75, 60, 45, 30]:
                resized = img.resize(size, Image.LANCZOS)
                buf = BytesIO()
                resized.save(buf, format="JPEG", quality=quality)
                b64 = base64.b64encode(buf.getvalue()).decode("utf-8")
                if len(b64) < 30000:
                    return b64
        buf = BytesIO()
        img.resize((100, 133), Image.LANCZOS).save(buf, format="JPEG", quality=25)
        return base64.b64encode(buf.getvalue()).decode("utf-8")
    except Exception:
        # Pillowが無い/失敗：無圧縮で素のBase64（HTML表示はできる）
        try:
            return base64.b64encode(photo_bytes).decode("utf-8")
        except Exception:
            return ""


# ── ルールベース自己PR生成 ────────────────────────────
KEYWORD_SENTENCES = {
    "正確性":           "正確性を意識しながら、丁寧に業務へ取り組むことができます。",
    "コミュニケーション": "相手の意図を汲み取り、円滑なコミュニケーションを大切にしてきました。",
    "継続力":           "一度決めたことを継続し、地道に努力を積み重ねることができます。",
    "課題解決":         "課題に対して原因を整理し、改善に向けて行動することができます。",
    "責任感":           "任された業務に責任を持ち、最後までやり遂げる姿勢を大切にしています。",
    "チームワーク":     "チームメンバーと連携しながら、協力して目標を達成することが得意です。",
    "柔軟性":           "状況に応じて柔軟に対応し、変化にも前向きに取り組むことができます。",
    "学習意欲":         "新しい知識やスキルを積極的に習得し、自己成長を大切にしています。",
    "リーダーシップ":   "チームをまとめ、目標達成に向けて率先して行動することができます。",
    "誠実さ":           "誠実に業務に向き合い、周囲からの信頼を大切にしてきました。",
    "効率化":           "業務の無駄を見つけ、より効率的な方法を考えながら取り組んできました。",
    "傾聴力":           "相手の話をしっかりと聞き、ニーズを把握した上で行動することができます。",
}
TONE_INTROS = {
    "丁寧": "これまでの経験を通じて、", "前向き": "挑戦を大切にしながら、",
    "落ち着いた": "着実に経験を積み重ねる中で、", "未経験向け": "異業種からの転職ではありますが、",
}
CLOSING_SENTENCES = {
    "事務職": "今後も、正確で円滑な業務運営に貢献していきたいと考えております。",
    "営業職": "今後も、お客様との信頼関係を大切にしながら、目標達成に貢献していきたいと考えております。",
    "エンジニア": "今後も、技術力を高めながら、安定したシステム運用や業務改善に貢献していきたいと考えております。",
    "販売・接客": "今後も、お客様に安心感を持っていただける対応を心がけ、満足度向上に貢献していきたいと考えております。",
    "未経験転職": "今後も、新しい知識を積極的に学びながら、早期に戦力となれるよう努力していきたいと考えております。",
    "その他": "今後も、自身の強みを活かしながら、組織に貢献していきたいと考えております。",
}


def generate_pr_text(job_type, keywords_str, episode, tone):
    """ルールベースで自己PR文を生成。"""
    parts = []
    intro = TONE_INTROS.get(tone, "これまでの経験を通じて、")
    if episode and episode.strip():
        parts.append(f"{intro}{episode.strip()}。")
    else:
        parts.append(f"{intro}以下の点を強みとして培ってきました。")
    keywords = [x.strip() for x in re.split(r'[,、 　]+', keywords_str or "") if x.strip()]
    matched = []
    for kw in keywords:
        for key, sentence in KEYWORD_SENTENCES.items():
            if key in kw or kw in key:
                if sentence not in matched:
                    matched.append(sentence)
                break
        else:
            if kw:
                matched.append(f"{kw}を活かして業務に取り組むことができます。")
    parts.extend(matched)
    parts.append(CLOSING_SENTENCES.get(job_type, CLOSING_SENTENCES["その他"]))
    return "\n".join(parts)


# ══════════════════════════════════════════════════════
# Word(.docx)生成  ※python-docx/Pillowは関数内で遅延import
# ══════════════════════════════════════════════════════
def _float_last_picture(run, pos_x_cm=0.0, pos_y_cm=0.0):
    """run内の最後に追加したインライン画像を、前面配置(floating)に変換する。
    Word上で写真を自由に動かせる（体裁を崩さない）ようにするため。失敗しても無視。"""
    try:
        from docx.oxml.ns import qn
        from docx.shared import Cm

        drawing = run._r.find(qn("w:drawing"))
        if drawing is None:
            return
        inline = drawing.find(qn("wp:inline"))
        if inline is None:
            return

        emu_x = str(int(Cm(pos_x_cm)))
        emu_y = str(int(Cm(pos_y_cm)))

        # <wp:inline> を <wp:anchor> に変換
        inline.tag = qn("wp:anchor")
        for a in ("distT", "distB", "distL", "distR"):
            inline.set(a, "0")
        inline.set("simplePos", "0")
        inline.set("relativeHeight", "251658240")
        inline.set("behindDoc", "0")
        inline.set("locked", "0")
        inline.set("layoutInCell", "1")
        inline.set("allowOverlap", "1")

        extent = inline.find(qn("wp:extent"))

        def _el(tag):
            from lxml import etree
            return etree.SubElement(inline, qn(tag))

        # simplePos（必須・ダミー）
        sp = _el("wp:simplePos"); sp.set("x", "0"); sp.set("y", "0")
        # 水平位置：列(セル)基準でオフセット
        hp = _el("wp:positionH"); hp.set("relativeFrom", "column")
        hpo = _el("wp:posOffset"); hpo.text = emu_x; hp.append(hpo)
        # 垂直位置：段落基準でオフセット
        vp = _el("wp:positionV"); vp.set("relativeFrom", "paragraph")
        vpo = _el("wp:posOffset"); vpo.text = emu_y; vp.append(vpo)
        # extentを正しい位置へ移動
        if extent is not None:
            inline.remove(extent); inline.append(extent)
        # 折り返し：前面（テキストの前面に浮かせる）
        _el("wp:wrapNone")
        # docPr等は元のまま末尾へ
        for tag in ("wp:docPr", "wp:cNvGraphicFramePr", "a:graphic"):
            child = inline.find(qn(tag))
            if child is not None:
                inline.remove(child); inline.append(child)
    except Exception:
        pass


def _set_cell(cell, text):
    from docx.shared import Pt
    for para in cell.paragraphs:
        for run in para.runs:
            run.text = ""
    if cell.paragraphs:
        run = cell.paragraphs[0].add_run(str(text) if text else "")
        run.font.size = Pt(10.5)
    else:
        cell.text = str(text) if text else ""


def make_rirekisho(d):
    """履歴書テンプレに流し込み docx の BytesIO を返す。"""
    from docx import Document
    from docx.shared import Cm
    from PIL import Image

    if not TEMPLATE_FILE.exists():
        raise FileNotFoundError("rirekisho_template.docx が見つかりません。")
    doc = Document(BytesIO(TEMPLATE_FILE.read_bytes()))

    # タイトル行の「○年○月○日現在」を本日の日付に
    try:
        for run in doc.paragraphs[1].runs:
            if "現在" in run.text:
                t = datetime.now()
                run.text = f"　　{t.year}年{t.month}月{t.day}日現在"
                break
    except Exception:
        pass

    edu_list = d.get("education", [])
    car_list = d.get("career", [])
    lic_list = d.get("licenses", [])

    t0 = doc.tables[0]
    _set_cell(t0.rows[0].cells[1], d.get("furigana_name", ""))
    _set_cell(t0.rows[1].cells[1], d.get("name", ""))
    _set_cell(t0.rows[1].cells[4], d.get("gender", ""))
    _set_cell(t0.rows[2].cells[1], f"{d.get('birthday','')}（満{d.get('age','')}歳）")
    _set_cell(t0.rows[3].cells[1], d.get("furigana_address", ""))
    _set_cell(t0.rows[4].cells[1], f"〒{d.get('postal','')}　{d.get('address','')}")
    _set_cell(t0.rows[5].cells[1], d.get("phone", ""))
    _set_cell(t0.rows[5].cells[4], d.get("email", ""))

    t1 = doc.tables[1]
    for i, e in enumerate(edu_list[:6]):
        r = i + 2
        if r < len(t1.rows):
            _set_cell(t1.rows[r].cells[0], e.get("year", ""))
            _set_cell(t1.rows[r].cells[1], e.get("month", ""))
            _set_cell(t1.rows[r].cells[2], e.get("content", ""))
    for i, j in enumerate(car_list[:9]):
        r = i + 9
        if r < len(t1.rows):
            _set_cell(t1.rows[r].cells[0], j.get("year", ""))
            _set_cell(t1.rows[r].cells[1], j.get("month", ""))
            _set_cell(t1.rows[r].cells[2], j.get("content", ""))

    t2 = doc.tables[2]
    for i, lic in enumerate(lic_list[:3]):
        r = i + 1
        if r < len(t2.rows):
            _set_cell(t2.rows[r].cells[0], lic.get("year", ""))
            _set_cell(t2.rows[r].cells[1], lic.get("month", ""))
            _set_cell(t2.rows[r].cells[2], lic.get("content", ""))

    t3 = doc.tables[3]
    _ch = str(d.get("commute_h", "") or "").strip()
    _cm = str(d.get("commute_m", "") or "").strip()
    if _ch or _cm:
        _set_cell(t3.rows[1].cells[0], f"約{_ch or '0'}時間{_cm or '0'}分")
    _set_cell(t3.rows[1].cells[1], d.get("nearest_station", ""))
    _set_cell(t3.rows[1].cells[2], f"（配偶者を除く）{d.get('dependents','0')}人")
    _set_cell(t3.rows[1].cells[3], d.get("spouse", "無"))
    _set_cell(t3.rows[1].cells[4], d.get("spouse_support", "無"))

    _set_cell(doc.tables[4].rows[1].cells[0], d.get("pr", ""))
    if len(doc.tables) > 5:
        _set_cell(doc.tables[5].rows[1].cells[0], d.get("hope", ""))

    # 証明写真
    photo_b64 = d.get("photo_b64")
    if photo_b64:
        try:
            img = Image.open(BytesIO(base64.b64decode(photo_b64))).convert("RGB")
            img = img.resize((int(3 / 4 * 600), 600), Image.LANCZOS)
            img_buf = BytesIO()
            img.save(img_buf, format="JPEG", quality=90)
            img_buf.seek(0)
            cell = t0.rows[0].cells[5]
            for para in cell.paragraphs:
                for run in para.runs:
                    run.text = ""
            if cell.paragraphs:
                run = cell.paragraphs[0].add_run()
                run.add_picture(img_buf, width=Cm(3.5), height=Cm(4.6))
                # 前面配置に変換し、Word上で写真を自由に動かせるようにする
                _float_last_picture(run, pos_x_cm=0.0, pos_y_cm=0.0)
        except Exception:
            pass

    out = BytesIO()
    doc.save(out)
    out.seek(0)
    return out


def make_shokumu(d):
    """職務経歴書テンプレに流し込み docx の BytesIO を返す。"""
    from docx import Document
    from docx.shared import Pt, Cm

    if not SHOKUMU_TEMPLATE.exists():
        raise FileNotFoundError("shokumu_template.docx が見つかりません。")
    doc = Document(BytesIO(SHOKUMU_TEMPLATE.read_bytes()))
    paras = doc.paragraphs

    def set_run(para, text):
        for run in para.runs:
            run.text = ""
        if para.runs:
            para.runs[0].text = str(text) if text else ""
        else:
            para.add_run(str(text) if text else "")

    if paras[2].runs:
        paras[2].runs[0].text = f"{datetime.now().strftime('%Y年%m月%d日')}現在"
    set_run(paras[3], f"氏名　{d.get('name','')}")
    set_run(paras[5], d.get("summary", ""))
    set_run(paras[7], d.get("skills", ""))

    companies = d.get("companies", [])
    if companies:
        c = companies[0]
        set_run(paras[9], f"（１）{c.get('company_name','')}")
        set_run(paras[10], f"・事業内容：{c.get('business','')}")
        set_run(paras[11], f"・資本金：{c.get('capital','')}万円")
        set_run(paras[12], f"・従業員数：{c.get('employees','')}名")
        t = doc.tables[0]
        try:
            t.columns[0].width = Cm(4)
            t.columns[1].width = Cm(13)
        except Exception:
            pass

        def fill(cell, text):
            for para in cell.paragraphs:
                for run in para.runs:
                    run.text = ""
            if cell.paragraphs:
                cell.paragraphs[0].add_run(text)

        fill(t.rows[1].cells[0], f"{c.get('period_start','')} ～ {c.get('period_end','')}")
        fill(t.rows[1].cells[1], f"雇用形態：{c.get('employment_type','正社員')}　配属先：{c.get('department','')}")
        fill(t.rows[2].cells[1], "《業務内容》\n" + c.get("job_content", "") + "\n\n《実績》\n" + c.get("achievement", ""))

    for p in [p for p in doc.paragraphs if p.text.strip() in ["自己PR", "以上"]]:
        p._element.getparent().remove(p._element)

    def add_block(doc, idx, c):
        ph = doc.add_paragraph()
        r = ph.add_run(f"（{idx}）{c.get('company_name','')}")
        r.bold = True
        r.font.size = Pt(10.5)
        doc.add_paragraph(f"・事業内容：{c.get('business','')}")
        doc.add_paragraph(f"・資本金：{c.get('capital','')}万円　従業員数：{c.get('employees','')}名")
        tbl = doc.add_table(rows=3, cols=2)
        try:
            tbl.style = "Table Grid"
        except Exception:
            pass
        try:
            tbl.columns[0].width = Cm(4)
            tbl.columns[1].width = Cm(13)
        except Exception:
            pass
        tbl.rows[0].cells[0].text = "期間"
        tbl.rows[0].cells[1].text = "業務内容"
        tbl.rows[1].cells[0].text = f"{c.get('period_start','')} ～ {c.get('period_end','')}"
        tbl.rows[1].cells[1].text = f"雇用形態：{c.get('employment_type','正社員')}　配属先：{c.get('department','')}"
        tbl.rows[2].cells[0].text = ""
        tbl.rows[2].cells[1].text = "《業務内容》\n" + c.get("job_content", "") + "\n\n《実績》\n" + c.get("achievement", "")

    for i, c in enumerate(companies[1:], start=2):
        try:
            if isinstance(c, dict) and c.get("company_name"):
                add_block(doc, i, c)
        except Exception:
            continue

    ph = doc.add_paragraph()
    r = ph.add_run("自己PR")
    r.bold = True
    r.font.size = Pt(10.5)
    doc.add_paragraph(d.get("pr", ""))
    doc.add_paragraph("以上")

    out = BytesIO()
    doc.save(out)
    out.seek(0)
    return out


# ══════════════════════════════════════════════════════
# 代替出力（標準ライブラリのみ・必ず動く）
#   - build_print_html : 印刷/PDF保存用HTML（履歴書＋職務経歴書）
#   - build_plain_text : コピー用テキスト
# ══════════════════════════════════════════════════════
def _esc(s):
    return html.escape(str(s if s is not None else ""))


def _multiline(s):
    return _esc(s).replace("\n", "<br>")


def build_print_html(d):
    """履歴書＋職務経歴書の印刷/PDF用HTMLを返す（python-docx不要・必ず動く）。"""
    today = datetime.now()
    date_str = f"{today.year}年{today.month}月{today.day}日"

    photo_html = ""
    if d.get("photo_b64"):
        photo_html = (
            f'<img class="photo" src="data:image/jpeg;base64,{d["photo_b64"]}" alt="証明写真">'
        )
    else:
        photo_html = '<div class="photo nophoto">写真</div>'

    def rows(items, empty="　"):
        out = []
        for it in items:
            if it.get("content"):
                out.append(
                    f"<tr><td class='ym'>{_esc(it.get('year',''))}</td>"
                    f"<td class='ym'>{_esc(it.get('month',''))}</td>"
                    f"<td>{_esc(it.get('content',''))}</td></tr>"
                )
        if not out:
            out.append(f"<tr><td class='ym'></td><td class='ym'></td><td>{empty}</td></tr>")
        return "".join(out)

    ch = str(d.get("commute_h", "") or "").strip()
    cm = str(d.get("commute_m", "") or "").strip()
    commute = f"約{ch or '0'}時間{cm or '0'}分" if (ch or cm) else ""

    # 職務経歴
    comp_html = []
    for i, c in enumerate(d.get("companies", [])):
        if not c.get("company_name"):
            continue
        comp_html.append(f"""
        <div class="company">
          <h3>（{i+1}）{_esc(c.get('company_name',''))}</h3>
          <p>事業内容：{_esc(c.get('business',''))} ／ 資本金：{_esc(c.get('capital',''))}万円 ／ 従業員数：{_esc(c.get('employees',''))}名</p>
          <table class="ct">
            <tr><th>期間</th><td>{_esc(c.get('period_start',''))} ～ {_esc(c.get('period_end',''))}（{_esc(c.get('period_years',''))}）</td></tr>
            <tr><th>雇用形態</th><td>{_esc(c.get('employment_type',''))}　配属先：{_esc(c.get('department',''))}</td></tr>
            <tr><th>業務内容</th><td>{_multiline(c.get('job_content',''))}</td></tr>
            <tr><th>実績</th><td>{_multiline(c.get('achievement',''))}</td></tr>
          </table>
        </div>""")
    comp_html = "".join(comp_html) or "<p>（職歴の入力がありません）</p>"

    return f"""<!doctype html><html lang="ja"><head><meta charset="utf-8">
<style>
  * {{ box-sizing: border-box; }}
  body {{ font-family: "Yu Gothic","Hiragino Kaku Gothic ProN",sans-serif; color:#111; margin:0; padding:16px; }}
  .toolbar {{ position:sticky; top:0; background:#fff; padding:8px 0 12px; border-bottom:1px solid #ddd; margin-bottom:16px; }}
  .btn {{ font-size:15px; padding:10px 18px; border:none; border-radius:8px; background:#2563eb; color:#fff; cursor:pointer; }}
  h1 {{ font-size:20px; text-align:center; letter-spacing:.3em; margin:0 0 4px; }}
  .date {{ text-align:right; font-size:12px; margin-bottom:8px; }}
  table {{ width:100%; border-collapse:collapse; margin-bottom:10px; }}
  th, td {{ border:1px solid #444; padding:6px 8px; font-size:13px; vertical-align:top; }}
  th {{ background:#f2f4f7; white-space:nowrap; width:120px; text-align:left; }}
  td.ym {{ width:60px; text-align:center; white-space:nowrap; }}
  .top {{ display:flex; gap:12px; }}
  .top .info {{ flex:1; }}
  .photo {{ width:3.5cm; height:4.6cm; object-fit:cover; border:1px solid #888; }}
  .nophoto {{ display:flex; align-items:center; justify-content:center; color:#999; font-size:12px; }}
  .sec {{ font-weight:bold; margin:14px 0 4px; border-left:4px solid #2563eb; padding-left:8px; }}
  .page2 {{ page-break-before: always; margin-top:28px; }}
  .company {{ margin-bottom:12px; }}
  .company h3 {{ font-size:14px; margin:6px 0; }}
  @media print {{ .toolbar {{ display:none; }} body {{ padding:0; }} }}
  @page {{ size: A4; margin: 14mm; }}
</style></head><body>
<div class="toolbar">
  <button class="btn" onclick="doPrint()">🖨️ 印刷 / PDFで保存</button>
  <span style="font-size:12px;color:#666;margin-left:10px;">※ 印刷ダイアログで「PDFに保存」を選ぶとPDF化できます</span>
</div>

<div class="printarea">
<h1>履 歴 書</h1>
<div class="date">{date_str} 現在</div>
<div class="top">
  <table class="info">
    <tr><th>ふりがな</th><td>{_esc(d.get('furigana_name',''))}</td><th>性別</th><td>{_esc(d.get('gender',''))}</td></tr>
    <tr><th>氏名</th><td>{_esc(d.get('name',''))}</td><th>生年月日</th><td>{_esc(d.get('birthday',''))}（満{_esc(d.get('age',''))}歳）</td></tr>
    <tr><th>ふりがな</th><td colspan="3">{_esc(d.get('furigana_address',''))}</td></tr>
    <tr><th>現住所</th><td colspan="3">〒{_esc(d.get('postal',''))}　{_esc(d.get('address',''))}</td></tr>
    <tr><th>TEL</th><td>{_esc(d.get('phone',''))}</td><th>E-mail</th><td>{_esc(d.get('email',''))}</td></tr>
  </table>
  {photo_html}
</div>

<div class="sec">学歴・職歴</div>
<table><tr><td class="ym">年</td><td class="ym">月</td><td>学歴</td></tr>{rows(d.get('education',[]))}
{rows(d.get('career',[]))}</table>

<div class="sec">免許・資格</div>
<table><tr><td class="ym">年</td><td class="ym">月</td><td>免許・資格</td></tr>{rows(d.get('licenses',[]))}</table>

<table>
  <tr><th>通勤時間</th><td>{_esc(commute)}</td><th>最寄駅</th><td>{_esc(d.get('nearest_station',''))}</td></tr>
  <tr><th>扶養家族</th><td>{_esc(d.get('dependents',''))}人</td><th>配偶者</th><td>{_esc(d.get('spouse',''))} / 扶養義務 {_esc(d.get('spouse_support',''))}</td></tr>
</table>

<div class="sec">自己PR</div>
<table><tr><td>{_multiline(d.get('pr',''))}</td></tr></table>

<div class="sec">本人希望記入欄</div>
<table><tr><td>{_multiline(d.get('hope',''))}</td></tr></table>

<div class="page2">
  <h1 style="letter-spacing:.2em;">職 務 経 歴 書</h1>
  <div class="date">{date_str} 現在　氏名 {_esc(d.get('name',''))}</div>
  <div class="sec">職務要約</div>
  <table><tr><td>{_multiline(d.get('summary',''))}</td></tr></table>
  <div class="sec">活かせるスキル</div>
  <table><tr><td>{_multiline(d.get('skills',''))}</td></tr></table>
  <div class="sec">職務経歴</div>
  {comp_html}
  <div class="sec">自己PR</div>
  <table><tr><td>{_multiline(d.get('pr',''))}</td></tr></table>
</div>
</div>
<script>
function doPrint() {{
  try {{
    var head = document.head ? document.head.innerHTML : '';
    var content = document.querySelector('.printarea');
    var bodyHtml = content ? content.innerHTML : document.body.innerHTML;
    var w = window.open('', '_blank');
    if (!w) {{ window.print(); return; }}
    w.document.open();
    w.document.write('<!doctype html><html><head>' + head + '</head><body>' + bodyHtml + '</body></html>');
    w.document.close();
    w.focus();
    setTimeout(function() {{ w.print(); }}, 300);
  }} catch (e) {{
    try {{ window.print(); }} catch (e2) {{}}
  }}
}}
</script>
</body></html>"""


def build_plain_text(d):
    """コピー用プレーンテキスト。"""
    L = []
    L.append("【履歴書】")
    L.append(f"氏名：{d.get('furigana_name','')} / {d.get('name','')}　性別：{d.get('gender','')}")
    L.append(f"生年月日：{d.get('birthday','')}（満{d.get('age','')}歳）")
    L.append(f"住所：〒{d.get('postal','')} {d.get('address','')}（{d.get('furigana_address','')}）")
    L.append(f"TEL：{d.get('phone','')}　E-mail：{d.get('email','')}")
    ch = str(d.get("commute_h", "") or "").strip()
    cm = str(d.get("commute_m", "") or "").strip()
    if ch or cm:
        L.append(f"通勤時間：約{ch or '0'}時間{cm or '0'}分")
    L.append(f"最寄駅：{d.get('nearest_station','')}")
    L.append(f"扶養家族：{d.get('dependents','')}人　配偶者：{d.get('spouse','')}　扶養義務：{d.get('spouse_support','')}")
    L.append("\n■学歴")
    for e in d.get("education", []):
        if e.get("content"):
            L.append(f"　{e.get('year','')}年{e.get('month','')}月　{e.get('content','')}")
    L.append("■職歴")
    for c in d.get("career", []):
        if c.get("content"):
            L.append(f"　{c.get('year','')}年{c.get('month','')}月　{c.get('content','')}")
    L.append("■免許・資格")
    for li in d.get("licenses", []):
        if li.get("content"):
            L.append(f"　{li.get('year','')}年{li.get('month','')}月　{li.get('content','')}")
    L.append("\n■自己PR")
    L.append(d.get("pr", ""))
    L.append("\n■本人希望記入欄")
    L.append(d.get("hope", ""))
    L.append("\n\n【職務経歴書】")
    L.append("■職務要約")
    L.append(d.get("summary", ""))
    L.append("■活かせるスキル")
    L.append(d.get("skills", ""))
    L.append("■職務経歴")
    for i, c in enumerate(d.get("companies", [])):
        if not c.get("company_name"):
            continue
        L.append(f"（{i+1}）{c.get('company_name','')}　{c.get('period_start','')}〜{c.get('period_end','')}（{c.get('period_years','')}）")
        L.append(f"　事業内容：{c.get('business','')} ／ 資本金：{c.get('capital','')}万円 ／ 従業員数：{c.get('employees','')}名")
        L.append(f"　雇用形態：{c.get('employment_type','')}　配属先：{c.get('department','')}")
        if c.get("job_content"):
            L.append(f"　業務内容：\n{c.get('job_content','')}")
        if c.get("achievement"):
            L.append(f"　実績：\n{c.get('achievement','')}")
    return "\n".join(L)


# ── パース/ヘルパー（純粋関数） ───────────────────────
def get_index(options, value):
    try:
        return options.index(str(value)) if str(value) in options else 0
    except Exception:
        return 0


def parse_birthday(s):
    m = re.match(r"(\d+)年(\d+)月(\d+)日", str(s))
    return (m.group(1), m.group(2), m.group(3)) if m else ("", "", "")


def parse_yearmonth(s):
    m = re.match(r"(\d+)年(\d+)月", str(s))
    return (m.group(1), m.group(2)) if m else ("", "")


def parse_period(s):
    s = str(s)
    ym = re.match(r"(\d+)年(\d+)ヶ月", s)
    if ym:
        return ym.group(1), ym.group(2)
    y = re.match(r"(\d+)年", s)
    if y:
        return y.group(1), ""
    mo = re.match(r"(\d+)ヶ月", s)
    if mo:
        return "", mo.group(1)
    return "", ""
