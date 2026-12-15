# -*- coding: utf-8 -*-
"""
配布用 excel_tools.zip を作る。

Windowsのエクスプローラーは、UTF-8フラグ付きのZIPの日本語ファイル名を
正しく読めないことがある(文字化け)。日本語Windowsの既定である cp932 で
ファイル名を書き、UTF-8フラグを立てないようにする。
"""
import os
import sys
import zipfile

# --- ファイル名を cp932 で書く (UTF-8フラグを立てない) ---
_orig = zipfile.ZipInfo._encodeFilenameFlags


def _encode_cp932(self):
    # 新しい Python は flag_bits に UTF-8 の印 (0x800) を先に立てていることがあるので、ここで下ろす
    try:
        return self.filename.encode('ascii'), self.flag_bits & ~0x800
    except UnicodeEncodeError:
        try:
            return self.filename.encode('cp932'), self.flag_bits & ~0x800
        except UnicodeEncodeError:
            return _orig(self)


zipfile.ZipInfo._encodeFilenameFlags = _encode_cp932

HERE = os.path.dirname(os.path.abspath(__file__))

ENTRIES = [
    'xlsx_read.ps1',
    'form_import.ps1',
    'form_import_gui.ps1',
    'ecg_import.ps1',
    'yoyaku_export.ps1',
    'db_tool.ps1',
    'restore_backup.ps1',
    'seikyu_list.ps1',
    'kensin_web.ps1',
    'mask_testdb.ps1',
    'make_testdata.ps1',
    'export_testdb.ps1',
    'clinic_swap.ps1',
    'テストDB書き出し.bat',
    'check.ps1', 'check.bat',
    'check2.ps1', 'check2.bat',
    'check3.ps1', 'check3.bat',
    'check4.ps1', 'check4.bat',
    'check5.ps1', 'check5.bat',
    'check6.ps1', 'check6.bat',
    'check7.ps1', 'check7.bat',
    'check8.ps1', 'check8.bat',
    'check9.ps1', 'check9.bat',
    'check10.ps1', 'check10.bat',
    'check11.ps1', 'check11.bat',
    'check12.ps1', 'check12.bat',
    'check13.ps1', 'check13.bat',
    'check14.ps1', 'check14.bat',
    'check15.ps1', 'check15.bat',
    'check16.ps1', 'check16.bat',
    'check17.ps1', 'check17.bat',
    'check18.ps1', 'check18.bat',
    'check19.ps1', 'check19.bat',
    'start.bat',
    '心電図取込.bat',
    '元に戻す.bat',
    '請求一覧.bat',
    '東振協X線取込.bat',
    '健診ビューア.bat',
    '練習データ作成.bat',
    'クリニック名差替.bat',
    '組合名差替.bat',
    'USBで使うときは.txt',
    'テスト用PCの作り方.md',
    '開発の始め方.md',
    '接続先.txt.例',
    'form',
    '受付番号リスト_ひな形.xlsx',
    '健診結果_取込フォーマット.xlsx',
    '健診結果_取込フォーマット_氏名つき.xlsx',
    '加盟会社名簿_記入用紙.xlsx',
    '取込マニュアル.docx',
    '取込マニュアル.md',
]


def add(zf, rel):
    full = os.path.join(HERE, rel)
    if os.path.isdir(full):
        for name in sorted(os.listdir(full)):
            add(zf, os.path.join(rel, name))
        return
    if not os.path.exists(full):
        print('  [skip] %s (ありません)' % rel)
        return
    zf.write(full, rel.replace(os.sep, '/'))
    print('  %s' % rel)


def main():
    out = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, 'excel_tools.zip')
    if os.path.exists(out):
        os.remove(out)
    with zipfile.ZipFile(out, 'w', zipfile.ZIP_DEFLATED) as zf:
        for e in ENTRIES:
            add(zf, e)
    print('作成: %s (%d bytes)' % (out, os.path.getsize(out)))


if __name__ == '__main__':
    main()
