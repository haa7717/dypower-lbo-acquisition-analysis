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
            zo.writestr(it.filename, b)


if __name__ == "__main__":
    exe = shutil.which("soffice") or shutil.which("libreoffice")
    with tempfile.TemporaryDirectory() as d:
        subprocess.run([exe, f"-env:UserInstallation=file://{d}/p", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", d, str(F)], check=True, capture_output=True, timeout=900)
        shrink(Path(d) / F.name, F)
    print("계산 완료:", F)
