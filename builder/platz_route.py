"""PLATZ のロードマップ（00AIGod/ロードマップ2027）から、生徒ごとの教材の計画を月単位で組み立てる。

- 教材の並びは PLATZ の英語・数学・国語・社会・理科のロードマップのとおり。
- 生徒の参考書ルート（参考書ルート一覧）があればそれを優先し、ない科目はロードマップから志望校のレベルで選ぶ。
- 期間は 2027年1月 〜 受験の2月（高2 → 2028年2月、高1 → 2029年2月）。

生徒の情報（氏名など）はこのファイルに入れない。呼び出し側が渡す。
"""
import math

# ------------------------------------------------------------------ ロードマップ（PLATZ）
EN_WORDS = ["ターゲット1200", "ターゲット1900", "英検準1級 出る順パス単"]
EN_KAISHAKU = ["英文解釈の技術70", "英文解釈の技術100", "ポレポレ英文読解プロセス50"]
EN_LONG = ["英語長文レベル別問題集1", "英語長文レベル別問題集2", "英語長文レベル別問題集3", "英語長文レベル別問題集4",
           "英語長文ソリューション1", "やっておきたい英語長文300", "英語長文ポラリス1", "やっておきたい英語長文500",
           "英語長文ハイパートレーニング2", "英語長文ソリューション2", "英語長文レベル別問題集5",
           "やっておきたい英語長文700", "英語長文ハイパートレーニング3", "英語長文ポラリス2", "英語長文レベル別問題集6",
           "英語長文ソリューション3", "英語長文ポラリス3", "ルールズ4", "やっておきたい英語長文1000"]
EN_GRAMMAR_SCHOOL = "ネクステージ・Vintage（学校配布の文法書）"
EN_GRAMMAR_ZERO = "肘井学のゼロから英文法が面白いほどわかる本"
EN_WRITING = "ドラゴン・イングリッシュ基本英文100"
MATH = ["入門問題精講", "基礎問題精講", "1対1対応の数学", "良問プラチカ"]
GEN = ["田村のやさしく語る現代文", "入試現代文へのアクセス 基本編", "入試現代文へのアクセス 発展編",
       "入試現代文へのアクセス 完成編", "現代文と格闘する"]
KANJI = "漢字マスター1800（学校配布）"
KO_WORDS = "古文単語315"
KO_GRAMMAR = "古典文法ステップアップノート30"
KO_READ = ["マーク式基礎問題集 古文", "古文上達 基礎編 読解と演習56", "最強の古文 読解と演習50"]
KAN_KUKEI = "漢文早覚え速答法"
KAN_READ = ["マーク式基礎問題集 漢文", "漢文道場"]
HIST = {
    "日本史": dict(lecture="金谷の日本史「なぜ」と「流れ」がわかる本", drill=["38テーマ完成 スピードマスター日本史", "実力をつける日本史100題"],
                 memo="日本史 一問一答"),
    "世界史": dict(lecture="タテから見る世界史", drill=["38テーマ完成 スピードマスター世界史", "実力をつける世界史100題"],
                 memo="世界史 一問一答"),
}
HIST["地歴（未定）"] = dict(lecture="講義本（日本史：金谷の「なぜ」と「流れ」／世界史：タテから見る世界史）",
                          drill=["38テーマ完成 スピードマスター（日本史 or 世界史）", "実力をつける100題（日本史 or 世界史）"],
                          memo="一問一答（日本史 or 世界史）")
SCI_SCHOOL = "教科書傍用問題集（セミナーなど）"
SCI_JUMON = "重要問題集"

# 参考書ルート一覧の書名 → ロードマップの書名（同じ本を同じ名前で扱う）
ALIAS = {
    "ターゲット1200": "ターゲット1200", "ターゲット1900": "ターゲット1900",
    "英検準1級パス単（単熟語EX）": "英検準1級 出る順パス単（単熟語EX）",
    "ターゲット英熟語1000": "ターゲット英熟語1000",
    "英文解釈70": "英文解釈の技術70", "英文解釈100": "英文解釈の技術100", "ポレポレ英文解釈100": "ポレポレ英文読解プロセス50",
    "ネクステージ（ヴィンテージ）": EN_GRAMMAR_SCHOOL, "ポラリス英文法レベル1": "英文法ポラリス1",
    "英作文ハイパートレーニング 和文英訳編": "英作文ハイパートレーニング 和文英訳編",
    "入門問題精講": "入門問題精講", "基礎問題精講": "基礎問題精講", "1対1対応の数学": "1対1対応の数学",
    "文系数学の良問プラチカ": "文系数学の良問プラチカ",
    "田村のやさしい現代文": GEN[0], "早稲田の国語": "早稲田の国語", "得点奪取現代文": "得点奪取現代文",
    "古文単語315": KO_WORDS, "ステップアップノート30": KO_GRAMMAR, "マーク式古文": KO_READ[0],
    "古文上達56": KO_READ[1], "最強の古文": KO_READ[2], "ステップアップノート10": "漢文句法ステップアップノート10",
    "マーク式漢文": KAN_READ[0], "漢文道場": KAN_READ[1],
    "タテから見る世界史": "タテから見る世界史", "金谷の「なぜ」と「流れ」がわかる本": HIST["日本史"]["lecture"],
    "物理のエッセンス": "物理のエッセンス", "良問の風": "良問の風 物理", "化学の重要問題集": "化学重要問題集",
}

GOAL = {
    "単語": "毎週の範囲テストで全単語を覚える", "熟語": "毎週の範囲テストで全熟語を覚える",
    "文法": "全問正解まで3周", "解釈": "全例文の構造を説明できる", "長文": "解く→復習→音読（1冊ずつ）",
    "英作文": "例文を暗記して書ける", "数学": "例題を自力で解ける（3周）", "数学復習": "前の月の問題を解き直す",
    "現代文": "解説どおりに読めるまで復習", "漢字": "学校の範囲を毎週覚える", "古文単語": "全単語を覚える（毎日）",
    "古典文法": "活用・助動詞・敬語を完璧に", "古文読解": "全文を訳せる", "句法": "句形を覚えて書き下せる",
    "漢文読解": "書き下し・訳ができる", "講義": "流れをつかむ（授業の予習・復習）", "一問一答": "★の範囲を10周",
    "演習": "全問解けるまで復習", "理科": "全問解けるまで3周", "図説": "授業の復習で使う",
    "共テ": "教科書の範囲を終え、共通テストの問題で7割", "共テ過去問": "時間を計って解き、目標点を取る",
    "過去問": "時間を計って解き、合格最低点を超える",
}
MEMORY = {"単語", "熟語", "古文単語", "句法", "一問一答", "漢字"}   # 終わった後も「復習」を続ける

# 難易度（志望校） S=東大 A=難関 B=標準 C=基礎
LEVEL_OF_PATTERN = {
    "最難関国公立大（文系）": "S", "最難関国公立大（理系）": "A", "最難関私立大（文系）": "A", "最難関私立大（理系）": "A",
    "難関国公立大（文系）": "A", "難関国公立大（理系）": "A", "難関私立大（文系）": "A", "難関私立大（理工系）": "A",
    "国公立大（文系）": "B", "国公立大（理系）": "B",
}


def level_of(pattern):
    return LEVEL_OF_PATTERN.get(pattern, "C")


# ------------------------------------------------------------------ 月の扱い
def months(y1, m1, y2, m2):
    out, y, m = [], y1, m1
    while (y, m) <= (y2, m2):
        out.append((y, m))
        m += 1
        if m > 12:
            y, m = y + 1, 1
    return out


def timeline(grade, start=(2027, 1)):
    """高3の年度 Y3（Excel の『年度』。Y3年1月＝高2の1月）と、計画の月の並び（2027年1月〜Y3+1年2月）"""
    y3 = start[0] + (1 if grade == "高1" else 0)
    return y3, months(start[0], start[1], y3 + 1, 2)


def periods(grade, y3):
    """Markdown の表の列（期）"""
    cols = []
    if grade == "高1":
        cols += [("1〜3月（高1）", months(y3 - 1, 1, y3 - 1, 3)), ("4〜8月（高2）", months(y3 - 1, 4, y3 - 1, 8)),
                 ("9〜12月（高2）", months(y3 - 1, 9, y3 - 1, 12))]
    cols += [("1〜3月（高2）", months(y3, 1, y3, 3)), ("4〜6月（高3）", months(y3, 4, y3, 6)),
             ("7〜8月（夏）", months(y3, 7, y3, 8)), ("9〜10月", months(y3, 9, y3, 10)),
             ("11〜12月", months(y3, 11, y3, 12)), (f"1月（共テ）", months(y3 + 1, 1, y3 + 1, 1)),
             ("2月（本番）", months(y3 + 1, 2, y3 + 1, 2))]
    return cols


KI = [("1〜3月（高2）", "基礎の土台作り"), ("4〜6月（高3）", "基礎完成期"), ("7〜8月（夏）", "実力養成期（夏）"),
      ("9〜10月", "応用・過去問スタート"), ("11〜12月", "共通テスト・過去問演習"), ("1月（共テ）", "実戦期（共通テスト）"),
      ("2月（本番）", "本番（個別試験）")]
KI_KOU1 = [("1〜3月（高1）", "高1の総復習・学習習慣"), ("4〜8月（高2）", "基礎固め"), ("9〜12月（高2）", "基礎完成・苦手の解消")]


# ------------------------------------------------------------------ 計画の組み立て
class Book:
    def __init__(self, subject, cat, name, role, months_, memory=False, keep_to=None):
        self.subject, self.cat, self.name, self.role = subject, cat, name, role
        self.months = months_          # 取り組む月（このあと「復習」）
        self.memory = memory
        self.keep_to = keep_to         # 復習を続ける最後の月


def spread(chain, window):
    """教材を順番に window の月へ割り振る（1冊あたり同じくらいの月数）"""
    n, k = len(window), len(chain)
    if k == 0 or n == 0:
        return []
    out = []
    for i, name in enumerate(chain):
        a = math.floor(i * n / k)
        b = max(a, math.ceil((i + 1) * n / k) - 1)
        out.append((name, window[a:b + 1]))
    return out


def plan_student(st, pattern, route=None):
    """st: 生徒の情報（grade, bunri, juko, history, science, dev_e, dev_m, kokuritsu, no_math, hoshu）
    route: 参考書ルート一覧のその生徒の行（科目→書名のリスト）。なければ None
    戻り値: dict(y3, tl, level, sections=[(見出し, [Book])], notes=[...])"""
    grade = st["grade"]
    y3, tl = timeline(grade)
    lv = "C" if st.get("hoshu") else level_of(pattern)
    kokuritsu = st.get("kokuritsu", False)
    first_2 = (2027, 1)
    w = lambda a, b: [m for m in tl if a <= m <= b]  # noqa: E731
    aug3, dec3, jun3 = (y3, 8), (y3, 12), (y3, 6)
    late = (2027, 4) if grade == "高2" else (2027, 9)      # 長文・社会演習などを始める月
    hist_start = (2027, 4) if grade == "高2" else (y3 - 1, 9)
    notes = []
    R = {k: [ALIAS.get(x, x) for x in v] for k, v in (route or {}).items()}

    def books(subject, cat, chain, role, a, b, memory=False):
        res = []
        for name, ms in spread(chain, w(a, b)):
            res.append(Book(subject, cat, name, role, ms, memory or cat in MEMORY, keep_to=dec3 if (memory or cat in MEMORY) else None))
        return res

    sections = []
    # ---------------- 英語
    en = []
    words = R.get("英単語") or (EN_WORDS if lv in "SA" else EN_WORDS[:2])
    en += books("英語", "単語", words, "家", first_2, aug3)
    if R.get("英熟語"):
        en += books("英語", "熟語", R["英熟語"], "家", (2027, 4) if grade == "高2" else (2027, 9), aug3)
    gram = R.get("英文法") or ([EN_GRAMMAR_ZERO, EN_GRAMMAR_SCHOOL] if (lv == "C" or grade == "高1") else [EN_GRAMMAR_SCHOOL])
    en += books("英語", "文法", gram, "塾", first_2, jun3)
    kai = R.get("解釈") or (EN_KAISHAKU if lv in "SA" else EN_KAISHAKU[:2])
    en += books("英語", "解釈", kai, "塾", first_2 if grade == "高2" else (2027, 4), aug3)
    dev_e = st.get("dev_e")
    if lv == "S":
        long_ = EN_LONG[4:8] + EN_LONG[8:13] + EN_LONG[13:17] + [EN_LONG[18]]
    elif lv == "A":
        long_ = EN_LONG[2:12]
        if dev_e and dev_e >= 60:
            long_ = EN_LONG[4:12]
    elif lv == "B":
        long_ = EN_LONG[1:7]
    else:
        long_ = EN_LONG[0:5]
    if grade == "高1" and long_[0] in EN_LONG and EN_LONG.index(long_[0]) > 0:
        long_ = [EN_LONG[EN_LONG.index(long_[0]) - 1]] + long_     # 高1は1冊前から
    en += books("英語", "長文", long_, "塾", late, dec3)
    if R.get("英作文"):
        en += books("英語", "英作文", R["英作文"], "塾", (y3, 4), dec3)
    elif lv == "S":
        en += books("英語", "英作文", [EN_WRITING], "塾", (y3, 4), dec3)
    sections.append(("英語", en))

    # ---------------- 数学
    if not st.get("no_math"):
        if R.get("数学"):
            mchain = R["数学"]
        else:
            end = {"S": 4, "A": 3, "B": 2, "C": 2}[lv]
            beg = 0 if (grade == "高1" or lv == "C" or (st.get("dev_m") or 0) < 50) else 1
            mchain = MATH[beg:end]
            if lv == "S":
                mchain[-1] = ("文系" if st.get("bunri") == "文系" else "理系") + "数学の良問プラチカ"
        ma = books("数学", "数学", mchain, "塾", first_2, dec3)
        for b in list(ma):
            ma.append(Book("数学", "数学復習", b.name + "の解き直し", "家", b.months))
        sections.append(("数学", ma))

    # ---------------- 国語
    need_kokugo = st.get("kokugo", False)
    if need_kokugo:
        kstart = first_2 if grade == "高2" else (2027, 4)
        ko = []
        gen = R.get("現代文") or (GEN[:4] if lv in "SA" else GEN[:3])
        ko += books("現代文", "現代文", gen, "塾", kstart, dec3)
        ko += [Book("現代文", "漢字", KANJI, "家", w(first_2, aug3), True, dec3)]
        ko += books("古文", "古文単語", R.get("古文単語") or [KO_WORDS], "家", first_2, aug3)
        ko += books("古文", "古典文法", R.get("古典文法") or [KO_GRAMMAR], "塾", kstart, jun3)
        kr = R.get("古典読解") or (KO_READ if lv in "SA" else KO_READ[:2])
        ko += books("古文", "古文読解", kr, "塾", (2027, 4) if grade == "高2" else (2027, 9), dec3)
        ko += books("漢文", "句法", R.get("漢文文法") or [KAN_KUKEI], "家", kstart, aug3)
        ko += books("漢文", "漢文読解", R.get("漢文読解") or (KAN_READ if lv in "SA" else KAN_READ[:1]), "塾",
                    (y3, 4), dec3)
        sections.append(("国語", ko))

    # ---------------- 社会（地歴）
    for h in st.get("history", []):
        hs = []
        key = h
        hr = R.get(h)
        if hr:
            lecture = [x for x in hr if "金谷" in x or "タテ" in x]
            drill = [x for x in hr if "スピードマスター" in x or "100題" in x]
            memo = [x for x in hr if "一問一答" in x]
        else:
            lecture, drill, memo = [HIST[key]["lecture"]], HIST[key]["drill"][:2 if lv in "SA" else 1], [HIST[key]["memo"]]
        drill = [("38テーマ完成 スピードマスター" + key) if x == "スピードマスター" else x for x in drill]
        memo = [(key + " 一問一答") if x == "一問一答" else x for x in memo]
        hs += books(h, "講義", lecture, "家", hist_start, aug3)
        hs += books(h, "演習", drill, "塾", hist_start, dec3)
        hs += [Book(h, "一問一答", memo[0], "家", w(hist_start, aug3), True, dec3)] if memo else []
        hs += [Book(h, "図説", "教科書・用語集・図説", "家", w(hist_start, dec3))]
        sections.append((h, hs))

    # ---------------- 理科
    for s in st.get("science", []):
        ss = []
        sr = R.get(s.split("（")[0])
        chain = sr or [SCI_SCHOOL, SCI_JUMON]
        if sr and lv in "SA" and not any("重要問題集" in x for x in sr):
            pass
        ss += books(s, "理科", chain, "塾", first_2 if grade == "高2" else (2027, 4), dec3)
        ss += [Book(s, "図説", "図説（" + s.split("（")[0] + "）", "家", w(first_2 if grade == "高2" else (2027, 4), dec3))]
        sections.append((s, ss))

    # ---------------- 共通テストだけの科目
    kt = st.get("kyote_only", [])
    if kt:
        ks = []
        for s in kt:
            ks += [Book(s, "共テ", f"{s}：教科書傍用問題集 → 共通テスト対策問題集", "家", w((y3, 4), (y3, 12)))]
        sections.append(("共通テストだけで使う科目", ks))

    # ---------------- 過去問
    kako = []
    if st.get("hoshu"):
        return dict(y3=y3, tl=tl, level=lv, sections=sections, notes=notes)
    if kokuritsu or st.get("kyote_riyou"):
        kako += [Book("過去問", "共テ過去問", "共通テスト過去問（全受験科目）", "塾", w((y3, 9), (y3 + 1, 1)))]
    kako += [Book("過去問", "過去問", f"{st.get('school1') or '志望校'}の過去問", "塾", w((y3, 10), (y3 + 1, 2)))]
    sections.append(("過去問", kako))
    return dict(y3=y3, tl=tl, level=lv, sections=sections, notes=notes)


# ------------------------------------------------------------------ 表示
def cell_text(book, ms):
    """期（月の並び）の中での、その教材の状態"""
    inside = [m for m in ms if m in book.months]
    if inside:
        s = book.months[0] in inside
        e = book.months[-1] in inside
        if s and e:
            return "開始→完成"
        if s:
            return "開始"
        if e:
            return "完成"
        return "継続"
    if book.memory and book.months and book.keep_to:
        if any(book.months[-1] < m <= book.keep_to for m in ms):
            return "復習"
    return ""


def ym(m):
    return f"{m[0]}年{m[1]}月"
