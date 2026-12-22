"""Excel'de hesaplanmış tam çalışma kitabını sunum için iki dosyaya ayırır.

- sunum/Ham_Veri.xlsx : yalnızca "Veri" sayfası (ham çağrı kayıtları ve veri hazırlama sütunları)
- sunum/Islemler.xlsx : diğer 10 sayfa (Ki-kare, LCG, Kolmogorov, değişken üretimi, simülasyon, analiz)

Islemler.xlsx içindeki Veri!… başvuruları Excel dış bağlantısına ([1]Veri!…) çevrilir ve bağlantının
son değerleri dosyaya yazılır: Ham_Veri.xlsx aynı klasördeyken formüller canlıdır, değilken son değerler
görünür. Ayırma doğrudan XML üzerinde yapılır; grafikler, açıklamalar ve Veri Tabloları (Tekrarlar)
olduğu gibi korunur. Kullanım: excel_recalc.ps1'den sonra  py kod\\split_excel.py
"""
import re
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

sys.path.insert(0, str(Path(__file__).resolve().parent))
import model as M  # noqa: E402

SRC = M.SUNUM / "Cagri_Merkezi_Simulasyonu.xlsx"
HAM = M.SUNUM / "Ham_Veri.xlsx"
ISL = M.SUNUM / "Islemler.xlsx"
VERI_XML = "xl/worksheets/sheet2.xml"          # "Veri" sayfası (sheetId 2, rId2)
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
CT_SHEET = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"


def col_num(c):
    n = 0
    for ch in c:
        n = n * 26 + ord(ch) - 64
    return n


def col_name(n):
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


def read(zf):
    return {i.filename: zf.read(i.filename) for i in zf.infolist()}


def write(path, parts):
    tmp = path.with_suffix(".tmp")
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        # [Content_Types].xml ilk sırada olmalı
        for name in sorted(parts, key=lambda n: (n != "[Content_Types].xml", n)):
            z.writestr(name, parts[name])
    tmp.replace(path)


def app_xml(titles):
    t = "".join(f"<vt:lpstr>{escape(x)}</vt:lpstr>" for x in titles)
    return ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            '<Application>Microsoft Excel</Application><HeadingPairs><vt:vector size="2" baseType="variant">'
            '<vt:variant><vt:lpstr>Worksheets</vt:lpstr></vt:variant>'
            f'<vt:variant><vt:i4>{len(titles)}</vt:i4></vt:variant></vt:vector></HeadingPairs>'
            f'<TitlesOfParts><vt:vector size="{len(titles)}" baseType="lpstr">{t}</vt:vector></TitlesOfParts>'
            '</Properties>').encode()


def drop_parts(parts, names):
    """Parçaları, ilişkilerini ve içerik türü kayıtlarını siler."""
    ct = parts["[Content_Types].xml"].decode()
    for n in names:
        parts.pop(n, None)
        rel = re.sub(r"([^/]+)$", r"_rels/\1.rels", n)
        parts.pop(rel, None)
        ct = re.sub(r'<Override PartName="/%s"[^>]*/>' % re.escape(n), "", ct)
    parts["[Content_Types].xml"] = ct.encode()


def sheet_parts(parts, sheet):
    """Bir sayfanın kendisi ve ona bağlı çizim, grafik, açıklama parçaları."""
    out = [sheet]
    rel = re.sub(r"([^/]+)$", r"_rels/\1.rels", sheet)
    if rel in parts:
        for tgt in re.findall(r'Target="\.\./([^"]+)"', parts[rel].decode()):
            p = "xl/" + tgt
            out.append(p)
            drel = re.sub(r"([^/]+)$", r"_rels/\1.rels", p)
            if drel in parts:
                out += ["xl/" + t for t in re.findall(r'Target="\.\./([^"]+)"', parts[drel].decode())]
    return out


def remove_sheets(parts, keep_rids):
    wb = parts["xl/workbook.xml"].decode()
    rels = parts["xl/_rels/workbook.xml.rels"].decode()
    sheets = re.findall(r'<sheet name="([^"]+)" sheetId="\d+" r:id="(rId\d+)"/>', wb)
    targets = dict(re.findall(r'Id="(rId\d+)" Type="[^"]+/worksheet" Target="([^"]+)"', rels))
    drop = []
    for name, rid in sheets:
        if rid in keep_rids:
            continue
        wb = re.sub(r'<sheet name="%s" sheetId="\d+" r:id="%s"/>' % (re.escape(name), rid), "", wb)
        rels = re.sub(r'<Relationship Id="%s" [^>]*/>' % rid, "", rels)
        drop += sheet_parts(parts, "xl/" + targets[rid])
    # hesap zinciri silinen sayfalara başvurur: Excel açılışta yeniden kurar
    rels = re.sub(r'<Relationship Id="rId\d+" Type="[^"]+/calcChain" Target="calcChain.xml"/>', "", rels)
    drop.append("xl/calcChain.xml")
    parts["xl/workbook.xml"] = wb.encode()
    parts["xl/_rels/workbook.xml.rels"] = rels.encode()
    drop_parts(parts, drop)
    titles = [n for n, rid in sheets if rid in keep_rids]
    parts["docProps/app.xml"] = app_xml(titles)
    return titles


def veri_cells(parts):
    """Veri sayfasındaki her hücrenin Excel'in kaydettiği son değeri: {(sütun, satır): (tür, metin)}."""
    sst = re.findall(r"<si>(.*?)</si>", parts["xl/sharedStrings.xml"].decode(), re.S)
    sst = ["".join(re.findall(r"<t[^>]*>(.*?)</t>", s, re.S)) for s in sst]
    cells = {}
    for m in re.finditer(r'<c r="([A-Z]+)(\d+)"([^>]*?)(?:/>|>(.*?)</c>)', parts[VERI_XML].decode(), re.S):
        col, row, attrs, body = m.group(1), int(m.group(2)), m.group(3), m.group(4) or ""
        v = re.search(r"<v>(.*?)</v>", body, re.S)
        t = re.search(r't="(\w+)"', attrs)
        t = t.group(1) if t else "n"
        if t == "s":
            cells[(col, row)] = ("str", sst[int(v.group(1))])
        elif v is not None:
            cells[(col, row)] = ("str" if t in ("str", "inlineStr") else t, v.group(1))
        elif t == "str":
            cells[(col, row)] = ("str", "")
    return cells


REF = re.compile(r"(?<![\w\]!'])Veri!(\$?)([A-Z]+)(\$?)(\d+)(?::(\$?)([A-Z]+)(\$?)(\d+))?")


def main():
    if not SRC.exists():
        sys.exit(f"bulunamadı: {SRC} (önce build_excel.py ve excel_recalc.ps1)")
    with zipfile.ZipFile(SRC) as z:
        src = read(z)

    # ---------------------------------------------------------------- Ham_Veri.xlsx
    ham = dict(src)
    titles = remove_sheets(ham, {"rId2"})
    ham[VERI_XML] = ham[VERI_XML].replace(b"<sheetView ", b'<sheetView tabSelected="1" ', 1) \
        if b"tabSelected" not in ham[VERI_XML] else ham[VERI_XML]
    write(HAM, ham)
    print("kaydedildi:", HAM.name, titles)

    # ---------------------------------------------------------------- Islemler.xlsx
    isl = dict(src)
    cached = veri_cells(src)
    need = set()
    for name, data in list(isl.items()):
        if not (name.startswith("xl/worksheets/sheet") and name != VERI_XML):
            continue
        xml = data.decode()
        if "Veri!" not in xml:
            continue

        def fix_formula(fm):
            body = fm.group(2)
            for r in REF.finditer(body):
                c1, r1 = r.group(2), int(r.group(4))
                c2, r2 = (r.group(6), int(r.group(8))) if r.group(6) else (c1, r1)
                for cc in range(col_num(c1), col_num(c2) + 1):
                    for rr in range(r1, r2 + 1):
                        need.add((col_name(cc), rr))
            return fm.group(1) + REF.sub(lambda r: "[1]" + r.group(0), body) + fm.group(3)

        xml = re.sub(r"(<f[^>]*>)(.*?)(</f>)", fix_formula, xml, flags=re.S)
        isl[name] = xml.encode()
    remove_sheets(isl, {f"rId{i}" for i in range(1, 12) if i != 2})

    rows = {}
    for col, row in need:
        if (col, row) in cached:
            rows.setdefault(row, []).append(col)
    data = []
    for row in sorted(rows):
        cs = []
        for col in sorted(rows[row], key=col_num):
            t, v = cached[(col, row)]
            ta = ' t="str"' if t == "str" else (' t="b"' if t == "b" else (' t="e"' if t == "e" else ""))
            cs.append(f'<cell r="{col}{row}"{ta}><v>{escape(v)}</v></cell>')
        data.append(f'<row r="{row}">{"".join(cs)}</row>')
    isl["xl/externalLinks/externalLink1.xml"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<externalLink xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        f'xmlns:r="{NS_REL}"><externalBook r:id="rId1"><sheetNames><sheetName val="Veri"/></sheetNames>'
        f'<sheetDataSet><sheetData sheetId="0">{"".join(data)}</sheetData></sheetDataSet>'
        '</externalBook></externalLink>').encode()
    isl["xl/externalLinks/_rels/externalLink1.xml.rels"] = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        f'<Relationship Id="rId1" Type="{NS_REL}/externalLinkPath" Target="{HAM.name}" TargetMode="External"/>'
        '</Relationships>').encode()
    rels = isl["xl/_rels/workbook.xml.rels"].decode()
    rels = rels.replace("</Relationships>", f'<Relationship Id="rIdExt1" Type="{NS_REL}/externalLink" '
                                            'Target="externalLinks/externalLink1.xml"/></Relationships>')
    isl["xl/_rels/workbook.xml.rels"] = rels.encode()
    wb = isl["xl/workbook.xml"].decode()
    wb = wb.replace("</sheets>", '</sheets><externalReferences><externalReference r:id="rIdExt1"/>'
                                 '</externalReferences>', 1)
    isl["xl/workbook.xml"] = wb.encode()
    ct = isl["[Content_Types].xml"].decode()
    ct = ct.replace("</Types>", '<Override PartName="/xl/externalLinks/externalLink1.xml" ContentType='
                                '"application/vnd.openxmlformats-officedocument.spreadsheetml.externalLink+xml"/></Types>')
    isl["[Content_Types].xml"] = ct.encode()
    write(ISL, isl)
    print("kaydedildi:", ISL.name, f"(Veri'ye {len(need)} hücrelik dış bağlantı)")

    SRC.unlink()
    print("silindi:", SRC.name, "(tam kitap; build_excel.py + excel_recalc.ps1 ile yeniden üretilir)")


if __name__ == "__main__":
    main()
