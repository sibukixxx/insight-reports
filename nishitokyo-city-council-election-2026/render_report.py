#!/usr/bin/env python3
"""西東京市議選2026 レポート生成。master.py のコーディングから機械集計し、
evidence/ report/(md/html/pptx) analysis-results.json research-artifact.json
evidence-request.json を生成する。PDFは呼び出し側で LibreOffice 変換。"""
import html, json, pathlib, sys
from collections import Counter, defaultdict
sys.path.insert(0, str(pathlib.Path(__file__).parent))
import master as M

ROOT = pathlib.Path(__file__).resolve().parent.parent
REPORT = ROOT / "report"; REPORT.mkdir(exist_ok=True)
EV = ROOT / "evidence"
TITLE = "西東京市議会議員選挙 候補者34人の主張比較"
SUB = "選挙公報に基づく論点別調査レポート（2026年12月27日投開票）"
DATE = "2026年12月24日"
ORG = "TechVit Insight 調査"
CAND = {c[0]: c for c in M.CANDIDATES}
ISSUE = dict(M.ISSUES)
counts = {code: sum(1 for v in M.CODING.values() if code in v) for code, _ in M.ISSUES}
party_n = Counter(c[3] for c in M.CANDIDATES)
status_n = Counter(c[5] for c in M.CANDIDATES)

def lab(no):
    c = CAND[no]; return f"{c[1].replace(' ','')}（{c[4]}・{c[5]}）"
def esc(s): return str(s).replace("|", "／")

# ---------- evidence ----------
(EV / "candidates").mkdir(parents=True, exist_ok=True)
for c in M.CANDIDATES:
    no = c[0]
    lines = [f"# {no} {c[1]}（{c[3]}・{c[5]}・{c[6]}歳）", "",
             f"- 出典: 西東京市選挙公報（公式） {M.KOUHOU_URL}",
             f"- 公報掲載ページ: {M.KOUHOU_PAGE}",
             f"- 候補者届出一覧: {M.LIST_URL}",
             f"- 取得日: {M.RETRIEVED}",
             f"- 届出ウェブサイト等: {c[7] or '届出一覧に記載なし'}",
             f"- Web補完調査: {'実施済み（evidence/web/%02d.md）' % no if no in (10,11) else '未実施（公報のみで確認）'}",
             "", "## 公報に記載された主張の要旨（論点別）", ""]
    for code, name in M.ISSUES:
        if code in M.CODING[no]:
            lines.append(f"- {code} {name}: {M.CODING[no][code]}")
    lines += ["", "空欄の論点は「公報に記載なし」であり、反対や無関心を意味しない。〔実績〕は公約ではなく実績として書かれたもの。"]
    (EV / "candidates" / f"{no:02d}.md").write_text("\n".join(lines) + "\n", encoding="utf-8")

overview = f"""# 選挙の概要

- 西東京市議会議員選挙: 2026年12月20日告示、12月27日投開票、定数28、立候補34人（依頼時の「30人」ではなく34人が正しい）。
- 現職{status_n['現']}人・元職{status_n['元']}人・新人{status_n['新']}人。
- 党派別: """ + "、".join(f"{p}{party_n[p]}人" for p in M.PARTY_ORDER) + f"""
- 出典: 西東京市公式 選挙概要 {M.OVERVIEW_PAGE} ／ 候補者届出一覧 {M.LIST_PAGE} ／ 選挙公報 {M.KOUHOU_PAGE}
- 取得日: {M.RETRIEVED}
- 全34人の主張は選挙公報で確認できた（確認34人／公報で確認できなかった0人）。公式サイト等のWeb補完は10番・11番の2人のみ実施し、他32人は未補完。
"""
(EV / "01-election-overview.md").write_text(overview, encoding="utf-8")

# evidence-request.json（insight投入用に整備。実行結果は research-artifact.json 参照）
docs = [{"externalRef": "overview", "source": "document", "title": "選挙の概要", "content": overview,
         "metadata": {"url": M.OVERVIEW_PAGE, "retrievedAt": M.RETRIEVED}}]
for code, name in M.ISSUES:
    body = [f"論点{code} {name}（公報記載 {counts[code]}人／34人）",
            f"出典: 西東京市選挙公報 {M.KOUHOU_URL} 取得日 {M.RETRIEVED}",
            "空欄は公報に記載なしであり反対を意味しない。", ""]
    for no in range(1, 35):
        if code in M.CODING[no]:
            body.append(f"- {lab(no)}: {M.CODING[no][code]}")
    docs.append({"externalRef": f"issue-{code}", "source": "document", "title": f"論点{code} {name}",
                 "content": "\n".join(body), "metadata": {"url": M.KOUHOU_URL, "retrievedAt": M.RETRIEVED}})
for no in (10, 11):
    docs.append({"externalRef": f"web-{no}", "source": "document", "title": f"Web補完 {lab(no)}",
                 "content": (EV / "web" / f"{no}.md").read_text(encoding="utf-8"),
                 "metadata": {"retrievedAt": M.RETRIEVED}})
(ROOT / "evidence-request.json").write_text(json.dumps(
    {"contractVersion": "1", "idempotencyKey": "nishitokyo-election-2026-evidence-v1", "documents": docs},
    ensure_ascii=False, indent=2), encoding="utf-8")

# ---------- analysis json ----------
party_issue = {}
for p in M.PARTY_ORDER:
    members = [c[0] for c in M.CANDIDATES if c[3] == p]
    party_issue[p] = {"candidates": len(members),
                      "issueMentions": {code: sum(1 for n in members if code in M.CODING[n]) for code, _ in M.ISSUES}}
analysis = {
    "topic": "nishitokyo-city-council-election-2026",
    "generatedAt": "2026-12-24",
    "method": "選挙公報（西東京市公式）の全34人分転記を12論点にコーディングし機械集計。空欄は公報に記載なしであり反対を意味しない。",
    "insightRun": {
        "attempted": True, "completed": False,
        "detail": "2026-12-24、バックエンドClaude Code（claude -p --model fable）での再開実行を試みたが、実行環境のポリシー（proactivity_read_only_preparation）により Anthropic API への POST が 403 で拒否され、insight のサブスクリプション分析（claude:sonnet 経由）も同じ認証経路のため完走できなかった。evidence-request.json は投入可能な形で整備済み。分析数値は公報コーディングの機械集計による。",
    },
    "metrics": {"candidates": 34, "seats": 28, "confirmedByKouhou": 34, "unconfirmedByKouhou": 0,
                "webSupplemented": 2, "webNotSupplemented": 32,
                "status": dict(status_n), "parties": {p: party_n[p] for p in M.PARTY_ORDER},
                "issueMentions": {f"{c} {ISSUE[c]}": counts[c] for c, _ in M.ISSUES}},
    "partyIssueMentions": party_issue,
    "coding": {str(no): M.CODING[no] for no in range(1, 35)},
}
(ROOT / "analysis-results.json").write_text(json.dumps(analysis, ensure_ascii=False, indent=2), encoding="utf-8")
artifact = {
    "topic": "nishitokyo-city-council-election-2026", "generatedAt": "2026-12-24",
    "status": "EXPLORATORY_ONLY",
    "insightRun": analysis["insightRun"],
    "findings": [
        "公報記載が最も多い論点は防災26人、子育て・学童・居場所25人、高齢者・介護・医療・障害福祉25人で、生活インフラとケアが争点の中心。",
        "物価高・家計支援18人では、生活応援カード第2弾、給食費・制服代等の無償化と国保料引き下げ、減税・ムダ削減など手段が分かれる。",
        "学童の過密化解消と朝・放課後の居場所、駅ホームドアとはなバス等は党派を越えて繰り返し現れる共通課題。",
        "市有地・公共施設では、売却ストップと特養整備、文化拠点・図書館・庁舎整備、学校複合化の見直しなど用途の方向が分かれる。",
        "財源の明示は少なく、財政健全化・ムダ削減・ふるさと納税・財政力指数などに触れる候補は限られる（公報の紙面制約の影響もあり得る）。",
    ],
    "gaps": ["32人のWeb補完未実施", "公報以外の演説・SNS・チラシ未調査", "各施策の財源・実現可能性は未検証",
             "insight サブスクリプション分析は実行環境ポリシーで未完走（evidence-request.json 整備済み）"],
}
(ROOT / "research-artifact.json").write_text(json.dumps(artifact, ensure_ascii=False, indent=2), encoding="utf-8")

# ---------- report sections ----------
ISSUE_NOTES = {
 "A": "手段が分かれる論点。生活応援カード第2弾（自民系・参政の大浜など）、給食費・制服代・教材費の無償化と国保料引き下げ（共産3人）、奨学金返還・家賃補助（鈴木）、減税・ムダ削減（和田）、社会保障料低減（田中）など、給付・無償化・負担軽減の型が並ぶ。財源の明示は公報上は少ない。",
 "B": "学童クラブの過密化解消と、朝・放課後の子どもの居場所（「小1の壁」）が党派を越えた共通課題。病児保育・一時保育・送迎保育（鈴木）、ひとり親支援（納田・星野）、待機児童解消（田村）など対象の置き方に幅がある。",
 "C": "学校トイレ洋式化・空調・老朽化など施設整備と、いじめ・不登校・ネットいじめ、インクルーシブ教育、給食（地場産・無償化・安全）が並ぶ。田無三中の複合化・建て替えの扱い（見直しを求める中村、相談窓口・プール・図書室の併設を推進する佐藤）は具体的な分かれ目。",
 "D": "高齢者の見守り、特養ホーム・障がい者施設の整備（共産3人は市営住宅跡地の活用を明記）、家族介護者・ヤングケアラー・ケアラー支援、認知症・フレイル予防が中心。在宅医療・訪問看護（大村）、統合医療（山田）、ワクチン被害救済（長井）など独自色のある主張もある。",
 "E": "最多の記載。避難所の環境改善（トイレ・空調・雑魚寝解消・国際基準）、在宅避難者支援、感震ブレーカー補助、ペット同行避難、豪雨・浸水対策（白子川・石神井川）、防災DX・情報伝達が繰り返される。方向の対立というより、備えの優先順位の競合。",
 "F": "防犯カメラ・街灯、通学路の安全、特殊詐欺・闇バイト・強盗対策が中心。ストーカー対策（長井）、性犯罪抑止（田中）など被害者側に寄せた主張もある。",
 "G": "駅ホームドアの早期設置、はなバス増便・交通空白地域への移動手段（乗り合いタクシー等）、西武線の連続立体交差・高架化、歩道・道路・踏切の改善が柱。実現時期や事業主体（鉄道事業者・都・国）との関係は公報ではほとんど触れられていない。",
 "H": "田無駅南口・庁舎と文化拠点・新中央図書館、公園（ボール遊び・ドッグラン・ユニバーサル遊具）、完全分煙喫煙所、運転免許更新センター誘致、空き家対策が並ぶ。市営住宅跡地の売却ストップ（共産3人）は公共施設・市有地の使い方をめぐる明確な対立軸。",
 "I": "書かない・待たない窓口とDX、情報公開・市民参加、議会基本条例・議会報告会（森）、財政健全化・ムダ削減・ふるさと納税対策（井上）・財政力指数1.02（田中）など、行政の進め方と財政への姿勢が分かれる。不在者投票の外部立会人義務化（長井）のような選挙制度への提案もある。",
 "J": "農地・屋敷林・みどりの保全、地産地消が共通項。脱炭素・原発ゼロ（加藤）、PFAS・香害（丹羽）、太陽光パネルの弊害検証（長井）、ゼロカーボンシティ（星野）など、環境政策の方向には幅がある。",
 "K": "商店街・小規模事業者支援、創業支援、スポーツ・文化・学び直し、祭り・伝統文化の継承が中心。市外から人を集めて経済を回す（井上）という外向きの主張と、地域内の居場所・役割（加藤）のような内向きの主張が並ぶ。",
 "L": "平和・憲法（共産3人、納田、田村、丹羽、加藤）、国政への対決姿勢（共産3人の「高市政権に真向対決」）、カルト宗教被害対策（長井）、和文化共生（大浜）、日本の国柄（和田・冨永）、海外呼称NIPPON（田中）など、市政の枠を超える価値観の表明が集まる論点。選挙カーを使わない宣言（大村・田中）もここに含めた。",
}

sections = []  # (heading, [(kind, value)])
sections.append(("結論（争点の全体像）", [
    ("callout", "34人全員の選挙公報を12論点に整理すると、争点の中心は「防災（26人）」「子育て・学童・居場所（25人）」「高齢者・介護・医療・障害福祉（25人）」という生活とケアの基盤です。対立は方向そのものより、手段・対象・財源・市有地の使い方に現れます。"),
    ("ul", [
        "共通課題：学童の過密化解消と朝・放課後の居場所、避難所の環境改善、駅ホームドアとはなバス等、党派を越えて繰り返し現れる課題が多い。",
        "手段の分かれ目：物価高対策は「生活応援カード第2弾」「給食費・制服代等の無償化と国保料引き下げ」「減税・ムダ削減」など型が分かれる。財源の明示は公報上は少ない。",
        "市有地・公共施設の使い方：売却ストップと特養整備、文化拠点・新中央図書館・庁舎整備、学校複合化の見直しなど、用途の方向が分かれる。",
        "価値観の表明：平和・憲法、国政への姿勢、農と食、環境など、市政の枠を超える主張は候補者ごとの色が最も濃い。",
        "本レポートは特定候補・政党の推薦や優劣の断定をしない。空欄は「公報に記載なし」であり、反対や無関心を意味しない。",
    ]),
    ("table", [["論点", "公報に記載した候補者数（34人中）"]] +
              [[f"{c} {ISSUE[c]}", f"{counts[c]}人"] for c, _ in sorted(M.ISSUES, key=lambda x: -counts[x[0]])]),
]))
sections.append(("選挙の概要", [
    ("table", [["項目", "内容"],
               ["選挙", "西東京市議会議員選挙"],
               ["告示・投開票", "2026年12月20日告示、12月27日投開票"],
               ["定数・立候補者数", "定数28、立候補34人（依頼時の「30人」ではなく34人が正しいため、全34人を対象とした）"],
               ["現元新", f"現職{status_n['現']}人・元職{status_n['元']}人・新人{status_n['新']}人"],
               ["党派別", "、".join(f"{p}{party_n[p]}人" for p in M.PARTY_ORDER)],
               ["確認状況", "選挙公報で主張を確認できた34人／確認できなかった0人。公式サイト等のWeb補完は2人（下田純一・八巻明美）のみ実施、他32人は未補完"]]),
    ("p", "出典は西東京市公式の選挙概要・候補者届出一覧・選挙公報（取得日2026年12月23日）。候補者の年齢・現元新は届出一覧と報道に基づく整理による。"),
]))

issue_blocks = [("p", "各論点について、公報に記載した候補者と主張の要旨を示す。記載のない候補者は「公報に記載なし」であり、反対を意味しない。〔実績〕は公約ではなく実績として書かれたもの。")]
for code, name in M.ISSUES:
    rows = [["候補者", "公報の主張（要旨）"]]
    for no in range(1, 35):
        if code in M.CODING[no]:
            rows.append([lab(no), M.CODING[no][code]])
    issue_blocks.append(("h3", f"{code} {name}（{counts[code]}人／34人）"))
    issue_blocks.append(("p", ISSUE_NOTES[code]))
    issue_blocks.append(("table", rows))
sections.append(("論点ごとの比較", issue_blocks))

party_rows = [["党派", "人数"] + [c for c, _ in M.ISSUES]]
for p in M.PARTY_ORDER:
    party_rows.append([p, str(party_n[p])] + [str(party_issue[p]["issueMentions"][c]) for c, _ in M.ISSUES])
sections.append(("党派別の傾向", [
    ("p", "下表は党派ごとに、その論点を公報に記載した候補者数。人数の少ない党派は1人の記載で大きく動くため、割合ではなく実数で読むこと。無所属は候補者ごとに主張が異なり、党派としての傾向は読み取れない。"),
    ("table", party_rows),
    ("ul", [
        "日本共産党（3人）：3人がほぼ共通の公約セット（無償化・国保料引き下げ、特養整備と市営住宅跡地の売却ストップ、避難所の国際基準、ホームドアとはなバス、憲法・平和）を掲げる。",
        "公明党（4人）：防災・防犯と生活応援カード等の実績訴求が目立ち、個別の生活課題（見守り、学童・学校、図書館）に寄せた記載が多い。",
        "自由民主党（8人）：生活応援カード第2弾、ホームドア、書かない窓口など共通項はあるが、候補者ごとの重点（子育て、防災、交通、まちづくり）のばらつきが大きい。",
        "立憲民主党（3人）：学童・居場所と福祉・介護者支援、議会改革（森）など、候補者ごとの重点が分かれる。",
        "参政党（2人）：農地・地産地消・食と、子育て・学童に共通項がある。",
        "国民民主党（鈴木）・日本維新の会（山崎）・西東京・生活者ネットワーク（丹羽）は各1人。鈴木は子育て・家計支援の具体策、山崎は行財政・DXと文化拠点、丹羽は環境・食の安全と市民協働に重点が置かれている。",
        "無所属（11人）：現職の実績・課題訴求から、平和・環境・財政・選挙のあり方まで幅が最も広い。個別の主張は候補者一覧を参照。",
    ]),
]))

cand_rows = [["No", "候補者", "党派・現元新・年齢", "論点", "公報の主張（要旨）", "届出URL"]]
for c in M.CANDIDATES:
    no = c[0]
    cand_rows.append([str(no), c[1].replace(" ", ""), f"{c[3]}・{c[5]}・{c[6]}歳",
                      "・".join(sorted(M.CODING[no].keys())),
                      "／".join(f"{k}:{M.CODING[no][k]}" for k in sorted(M.CODING[no])),
                      c[7] or "記載なし"])
sections.append(("候補者一覧（主張要旨と出典）", [
    ("p", f"全34人。主張の出典は西東京市選挙公報 {M.KOUHOU_URL} （取得日{M.RETRIEVED}）。届出URLは候補者届出一覧の「ウェブサイト等アドレス」欄の公開情報。論点記号は前章のA〜Lに対応する。"),
    ("table", cand_rows),
]))
sections.append(("未確認事項", [
    ("ul", [
        "公式サイト・政党ページ等のWeb補完は下田純一（10番）・八巻明美（11番）の2人のみ実施済み。他32人は公報のみで確認しており、Web上の主張は未確認（evidence/web/ 参照）。",
        "街頭演説・SNS・チラシ・動画での主張は調査対象外。公報にない主張が存在する可能性がある。",
        "各施策の財源・費用・実現可能性・実現時期は検証していない。ホームドアや連続立体交差など事業主体が市以外にある施策も含め、公報の記載をそのまま整理した。",
        "候補者の経歴・実績の裏付けは検証していない。〔実績〕は公報の記載であることを示す記号にすぎない。",
        "insight（sibukixxx/insight）のサブスクリプション分析は、2026年12月24日の再開実行時に実行環境のポリシーでClaude Code経由のAPI接続が拒否され完走できなかった。evidence-request.json は投入可能な形で整備済みで、本レポートの数値は公報コーディングの機械集計による。",
    ]),
]))
sections.append(("方法と限界", [
    ("ul", [
        "選挙公報（西東京市公式PDF）の全34人分を転記し、主張を12論点にコーディングした。論点は公報の記載分布から抽出した。",
        "コーディングは要旨化であり、原文のニュアンスや条件付けが落ちている可能性がある。判断に使う場合は公報原文の確認を推奨する。",
        "公報は紙面が限られるため、記載の有無は候補者の関心の有無と一致しない。空欄は反対を意味しない。",
        "中立のため、特定候補・政党の推薦、優劣の断定、投票の呼びかけは行わない。個人情報（住所・電話等）は掲載していない。",
        "分析基盤は sibukixxx/insight＋techvit-insight（サブスクリプション経由・APIキー不使用）を想定し証拠を整備したが、上記の理由で分析エンジンの完走は未達。数値は再現可能な機械集計で代替した。",
    ]),
]))
sections.append(("出典", [
    ("ul", [
        f"西東京市 選挙公報 {M.KOUHOU_URL}（掲載ページ {M.KOUHOU_PAGE}、取得日{M.RETRIEVED}）",
        f"西東京市 候補者届出一覧 {M.LIST_URL}（掲載ページ {M.LIST_PAGE}、取得日{M.RETRIEVED}）",
        f"西東京市 選挙概要 {M.OVERVIEW_PAGE}（取得日{M.RETRIEVED}）",
        "下田純一 公式サイト https://nisitokyo-shimoda.jp/ ほか（evidence/web/10.md、取得日2026-12-23）",
        "八巻明美 公式サイト https://akesan.fc2.net ほか（evidence/web/11.md、取得日2026-12-23）",
        "候補者ごとの証拠記録は evidence/candidates/01.md〜34.md、論点別証拠は evidence-request.json を参照。",
    ]),
]))

# ---------- render md/html ----------
def render_md():
    L = [f"# {TITLE}", "", f"{SUB}｜{DATE}｜{ORG}", ""]
    for head, blocks in sections:
        L += [f"## {head}", ""]
        for kind, val in blocks:
            if kind == "p": L += [val, ""]
            elif kind == "h3": L += [f"### {val}", ""]
            elif kind == "callout": L += [f"> **{val}**", ""]
            elif kind == "ul": L += [f"- {i}" for i in val] + [""]
            elif kind == "table":
                L.append("| " + " | ".join(esc(c) for c in val[0]) + " |")
                L.append("|" + "---|" * len(val[0]))
                for row in val[1:]:
                    L.append("| " + " | ".join(esc(c) for c in row) + " |")
                L.append("")
    return "\n".join(L)

def render_html():
    css = ("body{font-family:'Noto Sans CJK JP',sans-serif;max-width:980px;margin:0 auto;padding:32px 20px 64px;color:#1a2332;line-height:1.8}"
           "header{border-bottom:4px solid #0b3d5c;padding-bottom:16px}h1{font-size:27px;color:#0b3d5c;margin:0 0 6px}"
           ".sub{color:#5a6b7d;font-size:14px}h2{font-size:20px;color:#0b3d5c;border-left:5px solid #15917b;padding-left:10px;margin:36px 0 12px}"
           "h3{font-size:16px;color:#0b3d5c;margin:24px 0 6px}table{border-collapse:collapse;width:100%;margin:12px 0;font-size:13px}"
           "th{background:#0b3d5c;color:#fff;text-align:left;padding:7px 9px}td{border-bottom:1px solid #dbe4ec;padding:7px 9px;vertical-align:top}"
           "tr:nth-child(even) td{background:#f2f6f9}.callout{background:#eef7f4;border:1px solid #15917b;border-radius:8px;padding:14px 16px;font-weight:600}"
           "footer{margin-top:48px;color:#5a6b7d;font-size:12px;border-top:1px solid #dbe4ec;padding-top:12px}")
    out = [f"<!DOCTYPE html><html lang='ja'><head><meta charset='utf-8'><meta name='viewport' content='width=device-width,initial-scale=1'>"
           f"<title>{html.escape(TITLE)}</title><style>{css}</style></head><body>",
           f"<header><h1>{html.escape(TITLE)}</h1><div class='sub'>{html.escape(SUB)}｜{DATE}｜{ORG}</div></header>"]
    for head, blocks in sections:
        out.append(f"<h2>{html.escape(head)}</h2>")
        for kind, val in blocks:
            if kind == "p": out.append(f"<p>{html.escape(val)}</p>")
            elif kind == "h3": out.append(f"<h3>{html.escape(val)}</h3>")
            elif kind == "callout": out.append(f"<div class='callout'>{html.escape(val)}</div>")
            elif kind == "ul": out.append("<ul>" + "".join(f"<li>{html.escape(i)}</li>" for i in val) + "</ul>")
            elif kind == "table":
                rows = ["<tr>" + "".join(f"<th>{html.escape(c)}</th>" for c in val[0]) + "</tr>"]
                for row in val[1:]:
                    rows.append("<tr>" + "".join(f"<td>{html.escape(c)}</td>" for c in row) + "</tr>")
                out.append("<table>" + "".join(rows) + "</table>")
    out.append(f"<footer>{ORG}｜{DATE}｜特定候補・政党の推薦や優劣の断定は行いません。空欄は公報に記載なしであり反対を意味しません。</footer></body></html>")
    return "\n".join(out)

SLIDES = [
    (TITLE, [SUB, DATE, ORG], "cover"),
    ("結論（争点の全体像）", [
        "中心は防災26人・子育て25人・高齢者/介護/医療25人（34人中）",
        "共通課題：学童過密と朝/放課後の居場所、避難所改善、ホームドア・はなバス",
        "分かれ目は手段・対象・財源・市有地の使い方",
        "推薦・優劣断定はしない。空欄＝公報に記載なし（反対ではない）",
    ], "bullets"),
    ("選挙の概要", [
        "2026年12月20日告示、12月27日投開票。定数28、立候補34人",
        f"現職{status_n['現']}人・元職{status_n['元']}人・新人{status_n['新']}人",
        "無所属11・自民8・公明4・立憲3・共産3・参政2・維新1・国民1・生活者ネット1",
        "公報で確認34人／未確認0人。Web補完は2人のみ、32人は未補完",
    ], "bullets"),
    ("論点別の記載人数", [f"{c} {ISSUE[c]}：{counts[c]}人" for c, _ in sorted(M.ISSUES, key=lambda x: -counts[x[0]])], "bullets"),
    ("物価高・子育て・教育", [
        "物価高18人：生活応援カード第2弾／無償化・国保料引き下げ／減税・ムダ削減",
        "子育て25人：学童過密解消と朝・放課後の居場所が共通課題",
        "教育19人：施設整備、いじめ・不登校、給食。田無三中の扱いが分かれ目",
    ], "bullets"),
    ("福祉・防災・防犯", [
        "高齢/介護/医療25人：見守り、特養整備、介護者支援、認知症・フレイル",
        "防災26人：避難所改善、在宅避難支援、感震ブレーカー、浸水対策",
        "防犯11人：防犯カメラ・街灯、通学路、詐欺・闇バイト対策",
    ], "bullets"),
    ("交通・まち・行財政", [
        "交通20人：ホームドア、はなバス・交通空白地域、西武線立体交差",
        "まち18人：田無駅南口・文化拠点・図書館、公園、喫煙所、市有地の用途",
        "行財政19人：書かない窓口・DX、情報公開・市民参加、議会改革、財政",
    ], "bullets"),
    ("環境・地域経済・価値観", [
        "環境12人：農地・屋敷林保全、地産地消。脱炭素から太陽光検証まで幅",
        "地域経済14人：商店街・小規模事業者支援、スポーツ・文化・学び",
        "平和/国政14人：憲法・平和、国政への姿勢など色が最も濃い論点",
    ], "bullets"),
    ("党派別の傾向", [
        "共産3人：ほぼ共通の公約セット（無償化、特養、市有地売却ストップ等）",
        "公明4人：防災・防犯と実績訴求、個別の生活課題",
        "自民8人：共通項はあるが候補者ごとの重点のばらつきが大きい",
        "立憲3人・参政2人・各1人の3党派・無所属11人は本文の表を参照",
    ], "bullets"),
    ("未確認事項と方法", [
        "32人はWeb未補完。演説・SNS・チラシは対象外",
        "財源・実現可能性・実績の裏付けは未検証",
        "insight分析は実行環境ポリシーで未完走。数値は公報コーディングの機械集計",
        "出典：西東京市公式の公報・届出一覧・選挙概要（2026-12-23取得）",
    ], "bullets"),
]

def render_pptx(path):
    from pptx import Presentation
    from pptx.dml.color import RGBColor
    from pptx.util import Inches, Pt
    NAVY = RGBColor(0x0B,0x3D,0x5C); TEAL = RGBColor(0x15,0x91,0x7B)
    DARK = RGBColor(0x1A,0x23,0x32); WHITE = RGBColor(0xFF,0xFF,0xFF)
    FONT = "Noto Sans CJK JP"
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    blank = prs.slide_layouts[6]
    def box(slide,x,y,w,h,text,size,color=DARK,bold=False):
        tb = slide.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h))
        tf = tb.text_frame; tf.word_wrap = True
        p = tf.paragraphs[0]; p.text = text; p.font.size = Pt(size)
        p.font.bold = bold; p.font.color.rgb = color; p.font.name = FONT
        return tb
    def bg(slide,color):
        f = slide.background.fill; f.solid(); f.fore_color.rgb = color
    for title, bullets, kind in SLIDES:
        s = prs.slides.add_slide(blank)
        if kind == "cover":
            bg(s, NAVY)
            box(s,0.9,2.0,11.5,1.6,title,40,WHITE,True)
            box(s,0.9,3.8,11.5,0.8,bullets[0],22,WHITE)
            box(s,0.9,5.6,11.5,0.6,f"{bullets[1]}｜{bullets[2]}",16,WHITE)
        else:
            bg(s, WHITE)
            bar = s.shapes.add_shape(1,Inches(0),Inches(0),Inches(13.333),Inches(1.05))
            bar.fill.solid(); bar.fill.fore_color.rgb = NAVY; bar.line.fill.background()
            box(s,0.7,0.22,12,0.7,title,30,WHITE,True)
            size = 19 if len(bullets) > 6 else 22
            tb = s.shapes.add_textbox(Inches(0.9),Inches(1.45),Inches(11.5),Inches(5.4))
            tf = tb.text_frame; tf.word_wrap = True
            for i,b in enumerate(bullets):
                p = tf.paragraphs[0] if i==0 else tf.add_paragraph()
                p.text = "・"+b; p.font.size = Pt(size); p.font.color.rgb = DARK
                p.font.name = FONT; p.space_after = Pt(12); p.line_spacing = 1.2
            box(s,0.7,7.02,12,0.35,f"{SUB}｜{DATE}",11,TEAL)
    prs.save(path)

if __name__ == "__main__":
    (REPORT/"report.md").write_text(render_md(), encoding="utf-8")
    (REPORT/"report.html").write_text(render_html(), encoding="utf-8")
    render_pptx(REPORT/"report.pptx")
    print("counts", counts)
    print("wrote", sorted(p.name for p in REPORT.iterdir()))
