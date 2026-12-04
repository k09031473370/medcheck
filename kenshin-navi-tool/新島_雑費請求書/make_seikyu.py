# -*- coding: utf-8 -*-
"""新島健診の雑費請求書 (事業所・健保宛) を作る。

去年の請求書のブックをひな形にして、請求先ごとに 1 シートずつ作る。
  請求額 = 雑費の合計 × その請求先の人数 ÷ 全体の人数 (円未満は四捨五入)
使い方:
  python3 make_seikyu.py ひな形.xlsx 設定.json 出力.xlsx
設定.json の形:
  {
    "発行日": "2026/12/04",
    "請求期間": "2026/11/22-24",
    "振込期限": "2027年1月31日",
    "雑費": [["スタッフ飛行機代金", 271800], ...],          (8 項目まで)
    "請求先": [{"請求先": "協会けんぽ", "宛名": "協会けんぽ", "人数": 264}, ...],
    "端数調整": ""                                           (宛名を書くと、その 1 枚で合計を雑費に合わせる)
  }
「請求先」は niijima_zappi.ps1 が出す 新島雑費_請求先別人数_*.csv の中身と同じ (請求先 = 協会けんぽ / 東京土建 / 事業所)。
受診者の氏名などの個人情報は使わない。
"""
import sys, json, re, copy, datetime
from decimal import Decimal, ROUND_HALF_UP
import openpyxl

FIXED = {"協会けんぽ": ("協会けんぽ", "全国健康保険協会 東京支部 御中"),
         "東京土建": ("東京土建", "東京土建国民健康保険組合 御中")}
HOJIN = ["株式会社", "有限会社", "合同会社", "合資会社", "合名会社", "一般社団法人", "一般財団法人"]
ITEM_ROWS = list(range(25, 33))      # 雑費の内訳を書く行 (B25:C32)
DATE_FMT = 'yyyy"年"m"月"d"日"'


def norm(s):
    """会社名を比べるときの形 (空白と「御中」を除く)"""
    return re.sub(r"[\s　]", "", str(s or "")).replace("御中", "")


def atena_of(name, last_year):
    """宛名。去年の請求書に同じ会社があれば去年の書き方、無ければ法人格の前後に半角空白を入れる"""
    key = norm(name)
    if key in last_year:
        return last_year[key]
    # 去年は法人格を付けずに書いていた会社 (「社会福祉法人 ○○協議会」→「○○協議会」) も、去年の書き方に合わせる
    for h in HOJIN + ["社会福祉法人", "医療法人", "特定非営利活動法人"]:
        if key.startswith(h) and key[len(h):] in last_year:
            return last_year[key[len(h):]]
    n = re.sub(r"[\s　]+", " ", str(name)).strip()
    for h in HOJIN:
        if n.startswith(h) and not n.startswith(h + " "):
            n = h + " " + n[len(h):].strip()
            break
        if n.endswith(h) and not n.endswith(" " + h):
            n = n[:-len(h)].strip() + " " + h
            break
    return n + "　御中"


def sheet_title(name, used):
    t = re.sub(r"[\\/*?:\[\]]", "", str(name)).strip()[:31] or "請求先"
    base, i = t, 2
    while t in used:
        t = (base[:28] + f"({i})"); i += 1
    used.add(t)
    return t


def main(template, settings_path, out_path):
    cfg = json.load(open(settings_path, encoding="utf-8"))
    items = cfg["雑費"]
    if not (1 <= len(items) <= len(ITEM_ROWS)):
        raise SystemExit(f"雑費の項目は 1〜{len(ITEM_ROWS)} 個にしてください (今 {len(items)} 個)")
    total = sum(int(a) for _, a in items)
    targets = [t for t in cfg["請求先"] if int(t["人数"]) > 0]
    n_all = sum(int(t["人数"]) for t in targets)
    if n_all <= 0:
        raise SystemExit("人数の合計が 0 です")
    bad = [t for t in targets if t["請求先"] not in ("協会けんぽ", "東京土建", "事業所")]
    if bad:
        raise SystemExit("請求先が決まっていない行があります: " + ", ".join(str(t.get("宛名")) for t in bad))

    wb = openpyxl.load_workbook(template)
    old_names = list(wb.sheetnames)
    tpl = wb[old_names[0]]
    last_year = {norm(wb[n]["B3"].value): wb[n]["B3"].value for n in old_names[2:]}
    y, m, d = [int(x) for x in re.split(r"[/\-.]", cfg["発行日"])]
    issue = datetime.datetime(y, m, d)

    rows = []
    for t in targets:
        n = int(t["人数"])
        amt = int((Decimal(total) * n / n_all).quantize(Decimal(1), rounding=ROUND_HALF_UP))
        if t["請求先"] in FIXED:
            title, atena = FIXED[t["請求先"]]
        else:
            # 「表記」があれば、宛名はそのとおりに書く (「御中」まで含めて書く)
            title, atena = t["宛名"], (t.get("表記") or atena_of(t["宛名"], last_year))
        rows.append({"title": title, "atena": atena, "n": n, "amt": amt, "raw": t["宛名"]})
    diff = sum(r["amt"] for r in rows) - total
    adj = (cfg.get("端数調整") or "").strip()
    if adj and diff != 0:
        hit = [r for r in rows if norm(r["raw"]) == norm(adj) or norm(r["title"]) == norm(adj)]
        if len(hit) != 1:
            raise SystemExit(f"端数調整の宛名「{adj}」が 1 つに決まりません")
        hit[0]["amt"] -= diff
        hit[0]["adjusted"] = -diff
        diff = 0

    new_sheets = []
    for r in rows:
        ws = wb.copy_worksheet(tpl)
        new_sheets.append((ws, r))
        ws.sheet_properties.tabColor = copy.copy(tpl.sheet_properties.tabColor)
        ws["E2"] = issue
        ws["E2"].number_format = DATE_FMT
        ws["B3"] = r["atena"]
        ws["D12"] = cfg["請求期間"]
        ws["D14"] = f"{r['n']}名 (全体で{n_all}名受診)"
        ws["D17"] = r["amt"]
        ws["C22"] = "※振込期限：" + cfg["振込期限"]
        for i, row_no in enumerate(ITEM_ROWS):
            if i < len(items):
                ws.cell(row_no, 2).value = items[i][0]
                ws.cell(row_no, 3).value = int(items[i][1])
            else:
                ws.cell(row_no, 2).value = None
                ws.cell(row_no, 3).value = None
    for n in old_names:
        del wb[n]
    # 去年のシートを消してから名前を付ける (同じ会社名のシートとぶつからないように)
    for i, (ws, r) in enumerate(new_sheets):
        ws.title = f"_tmp{i}"
    used = set()
    for ws, r in new_sheets:
        ws.title = sheet_title(r["title"], used)
        ws.print_area = "A1:G37"
        r["sheet"] = ws.title
    wb.active = 0
    wb.save(out_path)

    print(f"雑費の合計 {total:,} 円 / 全体 {n_all} 名 / 請求書 {len(rows)} 枚")
    for i, r in enumerate(rows, 1):
        note = f"  (端数調整 {r['adjusted']:+d} 円)" if r.get("adjusted") else ""
        print(f"{i:>3}  {r['n']:>4}名  {r['amt']:>10,} 円  {r['atena']}{note}")
    print(f"請求額の合計 {sum(r['amt'] for r in rows):,} 円 (雑費の合計との差 {sum(r['amt'] for r in rows) - total:+d} 円)")
    return rows


if __name__ == "__main__":
    if len(sys.argv) != 4:
        raise SystemExit("使い方: python3 make_seikyu.py ひな形.xlsx 設定.json 出力.xlsx")
    main(sys.argv[1], sys.argv[2], sys.argv[3])
