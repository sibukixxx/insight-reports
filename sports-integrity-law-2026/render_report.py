#!/usr/bin/env python3
"""Render customer report (MD/HTML/PPTX) from authored content grounded in
the Insight research artifact (research-artifact.json). PDF is made from
the PPTX with LibreOffice by the caller."""
import html
import pathlib

OUT = pathlib.Path(__file__).parent / "report"
OUT.mkdir(exist_ok=True)
TITLE = "スポーツの八百長防止で新法成立"
SUB = "スポーツ競技不正対策推進法 調査レポート（成立直後）"
DATE = "2026年12月23日"
ORG = "TechVit Insight 調査"

# (heading, [blocks]) block = ("p", text) | ("ul", [items]) | ("table", [rows]) | ("callout", text)
SECTIONS = [
    ("結論（30秒で読む）", [
        ("callout", "2026年12月23日、「スポーツ競技不正対策推進法」が参議院本会議で可決・成立しました。施行は2027年4月1日です。"),
        ("ul", [
            "選手・監督・コーチ・審判・団体役職員ら「試合等関係者」による八百長等の不正操作を法律で初めて正面から禁止し、第三者が要求・依頼・教唆することも禁じました（第4条）。",
            "ただし罰則はありません。実効性は、国の通報・相談体制、省庁とスポーツ団体の情報共有、団体自身の規則・処分、賭博・脅迫など既存法の取締りを組み合わせる「間接的抑止」で確保する設計です。",
            "背景は、日本の試合が海外の賭博対象になっていることと、オンラインカジノ等の問題です。2025年のスポーツ基本法改正（第29条の2、国の努力義務）を具体化した法律です。",
            "見るべき次の節目は、文部科学大臣の「基本方針」と通報体制の中身、そしてスポーツ振興くじの対象拡大論議との関係です。",
        ]),
    ]),
    ("何が起きたか", [
        ("table", [
            ["日付", "出来事"],
            ["2025年6月20日", "スポーツ基本法改正（令和7年法律第71号）公布。第29条の2で国の努力義務を新設"],
            ["2025年9月1日", "同改正施行"],
            ["2026年12月1日", "衆議院本会議で全会一致で可決（文部科学委員長提出の委員会発議・議員立法）"],
            ["2026年12月23日", "参議院本会議で可決・成立"],
            ["2027年4月1日", "施行（附則）"],
        ]),
        ("p", "報道上の略称は「スポーツ不正対策法」。正式名称は「スポーツ競技不正対策の推進に関する法律」です。"),
    ]),
    ("法律の中身（条文に基づく）", [
        ("table", [
            ["項目", "内容", "条文"],
            ["不正操作の定義", "自己・第三者の不正な利益目的で、試合の経過・結果に不当な影響を及ぼす行為（すべき行為をしない不作為も含む）", "第2条"],
            ["関連違法行為等", "不正操作を誘発するおそれのある賭博、脅迫、影響目的のネット上の誹謗中傷等", "第2条"],
            ["禁止", "試合等関係者は不正操作をしてはならない。何人も要求・依頼・教唆してはならない", "第4条"],
            ["罰則", "なし", "―"],
            ["基本方針", "文部科学大臣が策定・公表（関係行政機関の長に協議）", "第11条"],
            ["通報・相談", "国が体制を整備。通報者が不利益取扱いを受けないよう配慮", "第12条"],
            ["情報共有", "行政機関・日本スポーツ振興センター・スポーツ団体間（個人情報保護に配慮）", "第13条"],
            ["団体支援", "競技規則の整備・周知、発見の仕組み、違反者への適正かつ厳格な取扱いの確保を支援", "第14条"],
            ["関連違法行為対策", "情報の収集・分析・提供、取締りの強化、団体への支援", "第15条"],
            ["推進会議", "文科省・法務省・警察庁等の職員で構成。団体等による関係者会議の意見を聴く", "第18条"],
        ]),
        ("p", "基本理念（第3条）には、公正な環境の確保に加え、スポーツ団体の自主性・自律性の確保と、スポーツの多様性への配慮が明記されています。国が直接処分するのではなく、団体の自律を前提に国が基盤を整える構造です。"),
    ]),
    ("罰則がないのに、なぜ効くと言えるのか", [
        ("p", "Insightの分析（証拠4件、仮説と反証を併記）では、主仮説は次のとおりです。"),
        ("callout", "主仮説：本法は刑事・行政罰ではなく、団体の自主規則・処分、通報体制、情報共有、関連違法行為の取締り（既存法）を組み合わせた多層的な間接抑止で実効性を確保しようとしている。"),
        ("ul", [
            "根拠：禁止（第4条）と同時に、通報・相談（第12条）、情報共有（第13条）、団体の規則整備と厳格な取扱いの支援（第14条）、取締り強化（第15条）、推進会議（第18条）が繰り返し置かれている。",
            "賭博・脅迫・名誉毀損などは既存法で処罰対象であり、新法はその取締りと情報連携を強める側に回っている。",
            "団体の自主性・自律性（第3条）とも整合する。",
        ]),
        ("p", "ただし、別の説明も成り立ちます（分析で併記された競合仮説）。"),
        ("ul", [
            "理念法・枠組み法として第一段階にとどまり、罰則は将来の立法や既存法に委ねられている。",
            "罰則は、構成要件の明確性や団体自治への懸念から、全会一致を得るための政治的妥協で外された。",
            "努力義務中心のため、団体間で対応に差が出て、形式的な規則整備にとどまる恐れがある。",
        ]),
        ("p", "どちらが正しいかは、基本方針の内容、通報・処分の実績データ、立法過程の記録で見分けることになります。現時点の証拠だけでは因果は確定しません（Insight判定：EXPLORATORY_ONLY＝探索段階）。"),
    ]),
    ("誰に、どう影響するか", [
        ("table", [
            ["対象", "影響・求められる対応"],
            ["スポーツ団体", "競技規則・懲戒規程の整備と周知、不正の兆候を発見する仕組み、通報への対応が事実上求められる。国との情報共有の窓口整備も必要"],
            ["選手・監督・審判等", "不正操作の禁止が法律上の明文になった。外部からの働きかけを受けた場合の通報・相談先が国の体制として整備される"],
            ["第三者（賭博関係者等）", "要求・依頼・教唆も禁止対象。賭博・脅迫自体は既存法で取締り対象であり、情報収集・取締り強化が明記された"],
            ["関連事業者", "スポンサー・放映・くじ関連では、公正性担保の枠組みが整う一方、団体ごとの対応水準の差が評判リスクになる"],
            ["国・自治体", "基本方針の策定、通報体制、推進会議の運営、財政措置の努力義務"],
        ]),
    ]),
    ("スポーツ振興くじ拡大との関係（未検証の論点）", [
        ("p", "共同通信は、サッカー・バスケットボールで行われているスポーツ振興くじの対象競技を広げる動きがあり、新財源確保が目的だが八百長・賭博への懸念は根強く、新法が公正性を担保する方策の一つになるとの見方があると報じています。"),
        ("ul", [
            "読み方A：新法は、くじ拡大に伴う信頼確保の枠組みとしても機能し得る。",
            "読み方B：新法は海外賭博・オンラインカジノ対策として独立に立法され、くじとの関連は報道上の文脈付けにすぎない。",
            "条文と起草趣旨（スポーツベッティングの拡大、基本法29条の2の具体化）だけでは、どちらとも確定できない。審議記録と今後のくじ拡大の議論で確認が必要。",
        ]),
    ]),
    ("残された論点・次に見るポイント", [
        ("ul", [
            "基本方針（第11条）の中身：通報体制の具体像、情報共有の範囲と個人情報の扱い。",
            "団体ごとの規則整備・処分の実績とばらつき。努力義務がどこまで実効性を持つか。",
            "通報件数・発覚件数・処分件数など、施行後の定量データ（現時点では存在しない）。",
            "罰則を将来導入する議論が出るか。海外のマッチフィクシング法制との比較。",
            "スポーツ振興くじの対象拡大が進む場合、新法が前提条件としてどう位置づけられるか。",
        ]),
    ]),
    ("調査の方法と限界", [
        ("ul", [
            "証拠4件：法案条文（衆議院・一次情報）、時事通信・共同通信の成立報道、スポーツ基本法第29条の2、参議院の審議情報。取得日はいずれも2026年12月23日。",
            "分析は sibukixxx/insight（証拠駆動の研究エンジン）で、Claude Codeサブスクリプション経由のモデル（claude:sonnet）により実行。観察38件はすべて出典に接地し、根拠のない主張の割合は0でした。",
            "Insightの判定は EXPLORATORY_ONLY（探索段階）：1回の分析パスで、未解決の研究ギャップが16件あります。本レポートの仮説部分は確定した結論ではなく、競合する説明を併記しています。",
            "参議院の議案ページは12月1日現在の情報のため、12月23日の成立は報道で確認しています。官報公布・法律番号は未確認です。",
            "本レポートは法律の要約と分析であり、法的助言ではありません。",
        ]),
    ]),
    ("出典", [
        ("ul", [
            "衆議院「スポーツ競技不正対策の推進に関する法律案」本文 https://www.shugiin.go.jp/internet/itdb_gian.nsf/html/gian/honbun/houan/g22205007.htm",
            "時事通信「八百長防止へ対策強化 スポーツ不正対策法が成立」2026-12-23 https://www.jiji.com/jc/article?k=2026122301122&g=pol",
            "産経ニュース（共同通信）「八百長防止へ『スポーツ不正対策法』成立」2026-12-23 https://www.sankei.com/article/20261223-KBAM7L57L5J2JNKQLPDNHBTONM/",
            "スポーツ基本法（e-Gov法令検索）第29条の2 https://laws.e-gov.go.jp/law/423AC1000000078?occasion_date=20251119",
            "参議院 議案情報 https://www.sangiin.go.jp/japanese/joho1/kousei/gian/222/meisai/m222090222007.htm",
        ]),
    ]),
]

SLIDES = [
    (TITLE, [SUB, DATE, ORG], "cover"),
    ("結論", [
        "2026年12月23日、スポーツ競技不正対策推進法が成立。施行は2027年4月1日",
        "八百長等の不正操作と、第三者の要求・教唆を法律で禁止（第4条）",
        "罰則はなし。通報体制・情報共有・団体の処分・既存法の取締りによる間接的抑止",
        "背景：海外賭博・オンラインカジノ問題。2025年基本法改正の具体化",
    ], "bullets"),
    ("何が起きたか", [
        "2025年9月1日：スポーツ基本法改正施行（第29条の2＝国の努力義務）",
        "2026年12月1日：衆議院で全会一致で可決",
        "2026年12月23日：参議院で可決・成立",
        "2027年4月1日：施行",
    ], "bullets"),
    ("法律の中身", [
        "定義：不正な利益目的で試合の経過・結果に不当な影響（不作為も含む）",
        "禁止：試合等関係者の不正操作／何人による要求・依頼・教唆も禁止",
        "国の体制：基本方針、通報・相談、情報共有、推進会議（文科・法務・警察）",
        "団体支援：規則整備、発見の仕組み、厳格な取扱いの確保",
        "関連違法行為：賭博・脅迫・ネット中傷への情報収集と取締り強化",
    ], "bullets"),
    ("罰則なしで効くのか", [
        "主仮説：団体の処分＋通報＋情報共有＋既存法の取締りの多層的・間接的抑止",
        "競合仮説：理念法の第一段階／全会一致のための妥協／団体間格差の恐れ",
        "判定材料：基本方針、通報・処分実績、立法過程の記録",
        "現時点は探索段階（EXPLORATORY_ONLY）。因果は未確定",
    ], "bullets"),
    ("誰に影響するか", [
        "団体：規則・懲戒規程、発見の仕組み、通報対応、情報共有の窓口",
        "選手等：禁止が明文化。働きかけを受けた際の通報先が整備される",
        "第三者：要求・教唆も禁止。賭博・脅迫は既存法で取締り強化",
        "事業者：公正性担保が進む一方、団体ごとの対応差が評判リスク",
    ], "bullets"),
    ("論点と次の節目", [
        "基本方針と通報体制の具体像（個人情報の扱い含む）",
        "団体ごとの対応水準と処分実績のばらつき",
        "スポーツ振興くじ対象拡大との関係（報道上の見方、未検証）",
        "罰則導入の議論が将来出るか",
    ], "bullets"),
    ("方法・限界・出典", [
        "証拠4件：法案条文、時事・共同報道、基本法29条の2、審議情報（2026-12-23取得）",
        "分析：sibukixxx/insight＋Claude Codeサブスクリプション（APIキー不使用）",
        "観察38件すべて出典に接地。未解決ギャップ16件、探索段階の結論",
        "出典URLはHTML／Markdown版レポートに記載",
    ], "bullets"),
]


def render_md():
    lines = [f"# {TITLE}", "", f"{SUB}｜{DATE}｜{ORG}", ""]
    for head, blocks in SECTIONS:
        lines += [f"## {head}", ""]
        for kind, val in blocks:
            if kind == "p":
                lines += [val, ""]
            elif kind == "callout":
                lines += [f"> **{val}**", ""]
            elif kind == "ul":
                lines += [f"- {i}" for i in val] + [""]
            elif kind == "table":
                lines.append("| " + " | ".join(val[0]) + " |")
                lines.append("|" + "---|" * len(val[0]))
                for row in val[1:]:
                    lines.append("| " + " | ".join(row) + " |")
                lines.append("")
    return "\n".join(lines)


def render_html():
    css = """
    body{font-family:'Noto Sans CJK JP',sans-serif;max-width:860px;margin:0 auto;padding:32px 20px 64px;color:#1a2332;line-height:1.8;background:#fff}
    header{border-bottom:4px solid #0b3d5c;padding-bottom:16px;margin-bottom:8px}
    h1{font-size:28px;margin:0 0 6px;color:#0b3d5c} .sub{color:#5a6b7d;font-size:14px}
    h2{font-size:20px;color:#0b3d5c;border-left:5px solid #15917b;padding-left:10px;margin:36px 0 12px}
    table{border-collapse:collapse;width:100%;margin:12px 0;font-size:14px}
    th{background:#0b3d5c;color:#fff;text-align:left;padding:8px 10px}
    td{border-bottom:1px solid #dbe4ec;padding:8px 10px;vertical-align:top}
    tr:nth-child(even) td{background:#f2f6f9}
    .callout{background:#eef7f4;border:1px solid #15917b;border-radius:8px;padding:14px 16px;font-weight:600}
    ul{padding-left:1.4em} li{margin:6px 0}
    footer{margin-top:48px;color:#5a6b7d;font-size:12px;border-top:1px solid #dbe4ec;padding-top:12px}
    @media print{body{padding:0}}
    """
    out = [f"<!DOCTYPE html><html lang='ja'><head><meta charset='utf-8'>"
           f"<meta name='viewport' content='width=device-width,initial-scale=1'>"
           f"<title>{html.escape(TITLE)}</title><style>{css}</style></head><body>",
           f"<header><h1>{html.escape(TITLE)}</h1>"
           f"<div class='sub'>{html.escape(SUB)}｜{DATE}｜{ORG}</div></header>"]
    for head, blocks in SECTIONS:
        out.append(f"<h2>{html.escape(head)}</h2>")
        for kind, val in blocks:
            if kind == "p":
                out.append(f"<p>{html.escape(val)}</p>")
            elif kind == "callout":
                out.append(f"<div class='callout'>{html.escape(val)}</div>")
            elif kind == "ul":
                out.append("<ul>" + "".join(f"<li>{html.escape(i)}</li>" for i in val) + "</ul>")
            elif kind == "table":
                rows = ["<tr>" + "".join(f"<th>{html.escape(c)}</th>" for c in val[0]) + "</tr>"]
                for row in val[1:]:
                    rows.append("<tr>" + "".join(f"<td>{html.escape(c)}</td>" for c in row) + "</tr>")
                out.append("<table>" + "".join(rows) + "</table>")
    out.append(f"<footer>{ORG}｜{DATE}｜本レポートは法律の要約と分析であり、法的助言ではありません。</footer></body></html>")
    return "\n".join(out)


def render_pptx(path):
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt

    NAVY = RGBColor(0x0B, 0x3D, 0x5C)
    TEAL = RGBColor(0x15, 0x91, 0x7B)
    DARK = RGBColor(0x1A, 0x23, 0x32)
    WHITE = RGBColor(0xFF, 0xFF, 0xFF)
    FONT = "Noto Sans CJK JP"

    prs = Presentation()
    prs.slide_width = Inches(13.333)
    prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]

    def box(slide, x, y, w, h, text, size, color=DARK, bold=False):
        tb = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = tb.text_frame
        tf.word_wrap = True
        p = tf.paragraphs[0]
        p.text = text
        p.font.size = Pt(size)
        p.font.bold = bold
        p.font.color.rgb = color
        p.font.name = FONT
        return tb

    def bg(slide, color):
        fill = slide.background.fill
        fill.solid()
        fill.fore_color.rgb = color

    for title, bullets, kind in SLIDES:
        s = prs.slides.add_slide(blank)
        if kind == "cover":
            bg(s, NAVY)
            box(s, 0.9, 2.2, 11.5, 1.4, title, 44, WHITE, True)
            box(s, 0.9, 3.7, 11.5, 0.8, bullets[0], 24, WHITE)
            box(s, 0.9, 5.6, 11.5, 0.6, f"{bullets[1]}｜{bullets[2]}", 16, WHITE)
        else:
            bg(s, WHITE)
            bar = s.shapes.add_shape(1, Inches(0), Inches(0), Inches(13.333), Inches(1.05))
            bar.fill.solid(); bar.fill.fore_color.rgb = NAVY; bar.line.fill.background()
            box(s, 0.7, 0.22, 12, 0.7, title, 30, WHITE, True)
            tb = s.shapes.add_textbox(Inches(0.9), Inches(1.5), Inches(11.5), Inches(5.4))
            tf = tb.text_frame
            tf.word_wrap = True
            for i, b in enumerate(bullets):
                p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
                p.text = "・" + b
                p.font.size = Pt(22)
                p.font.color.rgb = DARK
                p.font.name = FONT
                p.space_after = Pt(18)
                p.line_spacing = 1.25
            box(s, 0.7, 7.02, 12, 0.35, f"{SUB}｜{DATE}", 11, TEAL)
    prs.save(path)


if __name__ == "__main__":
    (OUT / "report.md").write_text(render_md(), encoding="utf-8")
    (OUT / "report.html").write_text(render_html(), encoding="utf-8")
    render_pptx(OUT / "report.pptx")
    print("wrote", sorted(p.name for p in OUT.iterdir()))
