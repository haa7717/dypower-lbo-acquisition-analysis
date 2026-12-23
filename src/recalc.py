"""LibreOffice로 수식을 계산해 결과값을 파일에 저장한다. Excel에서 열면 다시 계산된다."""
import re
import shutil
import subprocess
import tempfile
import zipfile
from pathlib import Path
import openpyxl

F = Path(__file__).resolve().parents[1] / "model" / "LBO_Financial_Model.xlsx"


def values(path):
    """파일을 바꾸지 않고 계산된 값만 읽는다."""
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    if not exe:
        raise SystemExit("LibreOffice가 없습니다. Excel에서 파일을 열어 저장하면 됩니다.")
    with tempfile.TemporaryDirectory() as d:
        subprocess.run([exe, f"-env:UserInstallation=file://{d}/p", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", d, str(path)], check=True, capture_output=True, timeout=900)
        return openpyxl.load_workbook(Path(d) / Path(path).name, data_only=True)


REF = re.compile(r"(?<![A-Za-z0-9_$.])(\$?[A-Z]{1,3})(\d+)(?![\d(A-Za-z_])")


def share(xml):
    """아래로 이어지는 같은 수식을 Excel의 공유 수식으로 저장한다. 계산 내용은 같고 파일 크기만 줄어든다."""
    last, n, out = {}, 0, {}
    cell = re.compile(r'<c r="([A-Z]+)(\d+)"[^>]*><f>([^<]*)</f>')
    for x in cell.finditer(xml):
        c, r, f = x[1], int(x[2]), x[3]
        k = REF.sub(lambda q: f"{q[1]}[{int(q[2]) - r}]", f)
        g = last.get(c)
        if g and g["k"] == k and g["end"] == r - 1:
            g["end"] = r; g["m"].append(x.span(3))
        else:
            last[c] = g = dict(k=k, c=c, beg=r, end=r, m=[x.span(3)], f=f); out[(c, r)] = g
    ed = []
    for g in out.values():
        if len(g["m"]) < 3:
            continue
        for i, (a, b) in enumerate(g["m"]):
            ed.append((a - 3, b + 4, f'<f t="shared" ref="{g["c"]}{g["beg"]}:{g["c"]}{g["end"]}" si="{n}">{g["f"]}</f>' if i == 0 else f'<f t="shared" si="{n}"/>'))
        n += 1
    ed.sort(); p, buf = 0, []
    for a, b, t in ed:
        buf += [xml[p:a], t]; p = b
    return "".join(buf + [xml[p:]])


def shrink(src, dst):
    """기본값과 같은 XML 속성을 지우고 다시 압축한다. 수식과 값은 그대로다."""
    with zipfile.ZipFile(src) as zi, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as zo:
        for it in zi.infolist():
            b = zi.read(it)
            if it.filename.startswith("xl/worksheets/sheet"):
                for a in (b' aca="false"', b' t="n"', b' customFormat="false"', b' hidden="false"', b' customHeight="false"', b' outlineLevel="0"', b' collapsed="false"'):
                    b = b.replace(a, b"")
                b = re.sub(rb' ht="15"', b"", b)
                b = re.sub(rb"(<v>-?\d+\.\d{8})\d+(</v>)", rb"\1\2", b)
                if len(b) > 2_000_000:
                    b = share(b.decode("utf-8")).encode("utf-8")
            zo.writestr(it.filename, b)


if __name__ == "__main__":
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    with tempfile.TemporaryDirectory() as d:
        subprocess.run([exe, f"-env:UserInstallation=file://{d}/p", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", d, str(F)], check=True, capture_output=True, timeout=900)
        shrink(Path(d) / F.name, F)
    print("계산 완료:", F)
