# -*- coding: utf-8 -*-
"""結果報告書 301 の裏面 (Sheet1) の「医療生協の 8つの生活習慣・2つの健康指標」を、当院からの案内に入れ替えた 305 を作る。
使い方: python3 make_305.py 301のファイル.xlsx 出来上がり.xlsx
・Excel を通さず、xlsx の中の文字 (共有文字列) と、そのセルが指す番号だけを書き換える。
  セルの位置・結合・罫線・色・文字の大きさ・印刷の設定・差込み文字 (**…) には触らない。
・Sheet2 (表面) には触らない。
"""
import sys, zipfile, re, html

NEW = {
    # 見出しの文 (A36:AJ38)
    "A36": "健康診断の結果について、当院からのご案内です。",
    # 左の枠
    "B40": "精密検査・再検査が必要な方へ",
    # 判定の呼び名は、表面の「判定区分」の欄と同じにする (要再検・要精検・要治療 / 要注意・要観察)
    "B42": "　●「要再検」「要精検」「要治療」の判定がある方は、\r\n　　お早めに医療機関を受診してください。",
    "B45": "　●受診するときは、この結果報告書をお持ちください。\r\n　　紹介状が必要な方は、当院までご連絡ください。",
    "B49": "　●治療中の方は、主治医にこの結果をお見せください。",
    "B51": "　●自覚症状がある方は、判定にかかわらず\r\n　　早めに医療機関を受診してください。",
    "B54": "　●精密検査を受けた方は、その結果を次の健診の\r\n　　ときにお知らせください。",
    # 1 行は全角 25 文字までにする (26 文字だと、印刷で最後の 1 文字が次の行に送られて 3 行になり、枠からはみ出た)
    "B57": "　●「要注意」「要観察」の判定がある方は、\r\n　　生活習慣を見直し、次の健診で確かめましょう。",
    "B60": "　●受診先に迷うときは、当院までご相談ください。",
    "B62": "　●早めの受診が、病気の早期発見につながります。",
    # 右の枠
    "T40": "結果についてのお問い合わせ",
    "T42": "　●結果の見方や判定の意味で分からないことは、",
    "T44": "　　当院 (連絡先は上の欄) までお問い合わせください。",
    "T46": "　●この結果報告書は、次の健診まで大切に",
    "T48": "　　保管してください。",
    "T50": "　●毎年同じ時期に受けると、前の年と比べて",
    "T52": "　　体の変化に気づきやすくなります。",
    "T54": None,
}
# 元の文 (このとおりでなければ、違う版の 301 なので作らない)
OLD_HEAD = {"A36": "全国の医療生協では", "B40": "8つの生活習慣", "T40": "2つの健康指標", "B62": "　➑1日4回以上", "T54": "　　年1回、健康診断"}


def main(src, dst):
    zin = zipfile.ZipFile(src)
    ss = zin.read("xl/sharedStrings.xml").decode("utf-8")
    sh = zin.read("xl/worksheets/sheet1.xml").decode("utf-8")
    sis = re.findall(r"<si>.*?</si>", ss, re.S)

    def plain(si):
        si = re.sub(r"<rPh.*?</rPh>", "", si, flags=re.S)
        return html.unescape("".join(re.findall(r"<t[^>]*>(.*?)</t>", si, re.S)))

    # 元の文を確かめる
    for ref, head in OLD_HEAD.items():
        m = re.search(r'<c r="%s"[^>]*?t="s"[^>]*><v>(\d+)</v></c>' % ref, sh)
        if not m or not plain(sis[int(m.group(1))]).startswith(head):
            raise SystemExit(f"{ref} の文が思っていたものと違います。違う版の 301 のようなので作りません。")

    n_new = 0; n_blank = 0
    for ref, text in NEW.items():
        pat = re.compile(r'<c r="%s"([^>]*?)(?:/>|>.*?</c>)' % ref, re.S)
        m = pat.search(sh)
        if not m:
            raise SystemExit(f"{ref} のセルが見つかりません")
        attrs = re.sub(r'\s*t="[^"]*"', "", m.group(1))
        if text is None:
            cell = '<c r="%s"%s/>' % (ref, attrs)
            n_blank += 1
        else:
            # 改行は、元の 301 と同じく、そのままの CR+LF で書く (Excel は LF 1 つの改行として読む。&#13; にすると CR の文字が残る)
            t = html.escape(text, quote=False)
            sis.append('<si><t xml:space="preserve">%s</t></si>' % t)
            cell = '<c r="%s"%s t="s"><v>%d</v></c>' % (ref, attrs, len(sis) - 1)
            n_new += 1
        sh = sh[:m.start()] + cell + sh[m.end():]

    # 共有文字列を書き直す (前からある文字列は番号を変えずにそのまま残す)
    head = re.match(r"(.*?<sst [^>]*>)", ss, re.S).group(1)
    tail = ss[ss.rfind("</sst>"):]
    total_refs = len(re.findall(r't="s"', sh)) + len(re.findall(r't="s"', zin.read("xl/worksheets/sheet2.xml").decode("utf-8")))
    head = re.sub(r'count="\d+"', 'count="%d"' % total_refs, head)
    head = re.sub(r'uniqueCount="\d+"', 'uniqueCount="%d"' % len(sis), head)
    ss_new = head + "".join(sis) + tail

    with zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        for info in zin.infolist():
            data = zin.read(info.filename)
            if info.filename == "xl/sharedStrings.xml":
                data = ss_new.encode("utf-8")
            elif info.filename == "xl/worksheets/sheet1.xml":
                data = sh.encode("utf-8")
            zi = zipfile.ZipInfo(info.filename, date_time=info.date_time)
            zi.compress_type = zipfile.ZIP_DEFLATED
            zi.external_attr = info.external_attr
            zout.writestr(zi, data)
    print(f"作りました: {dst}  (書き換えたセル {n_new}・空にしたセル {n_blank})")


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2])
