"""Build a Windows installation ZIP from the checked-out, tracked template files."""
import hashlib
import re
import subprocess
import sys
import xml.etree.ElementTree as ET
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

ROOT = "C12_SolidWorksTemplate"
LIBRARIES = ["文件模板", "宏插件", "材质库", "焊件轮廓库", "设计库", "自定义属性", "文档图片"]
RECIPE = "备份设置/C12设置配方_不要手动导入.sldreg"
BOOK = "BOM/采购计划表.xlsx"
FIXED = {
    "README.md", RECIPE, BOOK, "BOM/C12_工程图.sldbomtbt",
    "工具/C12_restore.ps1", "工具/运行生成C12恢复备份.cmd",
    "工具/C12_BOM.cs", "工具/C12_BOM.ps1", "工具/导出采购BOM.cmd",
}
REQUIRED = FIXED | {
    "文件模板/C12_Part.PRTDOT", "文件模板/装配体.ASMDOT",
    "文件模板/C12_DRAW-A3.DRWDOT", "文件模板/C12-A3 .slddrt",
    "宏插件/一键导出.swp", "宏插件/frmAsmColor.swp",
    "宏插件/导出采购BOM.swp", "宏插件/PurchaseBOM.bmp",
    "宏插件/ExportPackage.bmp", "宏插件/AssemblyColorTool.bmp",
    "自定义属性/part.prtprp", "自定义属性/asem.asmprp",
    "自定义属性/draw.drwprp", "自定义属性/properties.txt",
}


def check_properties():
    names = Path("自定义属性/properties.txt").read_text(encoding="utf-8-sig").splitlines()
    if len(names) != len(set(names)):
        raise ValueError("Duplicate custom property names")
    assets = set((
        "is_asset 零件名 class asset_version is_tool is_fixture is_quick_changer quick_changer_side "
        "is_quick_changer_rack can_hold_contents is_adjustable connection_interface accepts_interfaces "
        "slots_num slot_type engagement has_QRcode QR_num QR_size QR_spacing 设计目的 设计原理 升版说明"
    ).split())
    bom = set("零件类型 零件名 图号 规格/型号 品牌 材质 供应商 单位 版本 备注 存货类型 物料大类 物料小类 采购链接 重量 所属单元".split())
    for filename, expected in (
        ("part.prtprp", assets | bom),
        ("asem.asmprp", assets | {"图号", "assembly_version", "is_workstation", "workstation_name"}),
        ("draw.drwprp", {"绘图", "审核", "修订", "图纸比例"}),
    ):
        doc = ET.parse(Path("自定义属性") / filename)
        ids = [c.attrib["PropName"] for c in doc.iter() if c.tag in ("GroupBox", "Control")]
        controls = {c.attrib["PropName"]: c for c in doc.iter("Control")}
        if len(ids) != len(set(ids)) or any(c.attrib["PropName"] not in ids for c in doc.iter("ChildControl")):
            raise ValueError(f"Duplicate or broken control reference in {filename}")
        if not expected <= controls.keys() or not controls.keys() <= set(names):
            raise ValueError(f"Missing properties in {filename} or properties.txt")
        if filename != "draw.drwprp":
            if any(c.get("ApplyTo") != "Global" for c in controls.values()):
                raise ValueError(f"Expected file-level properties in {filename}")
            editable = bom if filename == "part.prtprp" else {"图号"}
            if any(controls[k].get("ReadOnly") != "False" for k in editable):
                raise ValueError(f"Locked BOM field in {filename}")


def check_toolbar():
    recipe = Path(RECIPE).read_text(encoding="gbk")
    sections = dict(re.findall(r"(?ms)^\[[^\]\n]*\\SOLIDWORKS \d{4}\\([^\]\n]+)\]\n(.*?)(?=^\[|\Z)", recipe))
    macro = sections[r"User Defined Macros\03 - Macro Folder"].splitlines()
    qat = sections[r"User Interface\CommandManager\QAT\GB0"].splitlines()
    if ('"Macro Count"=dword:00000003' not in sections["User Defined Macros"].splitlines()
            or not {'"Project"="PurchaseBOM"', '"MacroMethod"="main"', '"Command Offset"=dword:00000002'} <= set(macro)
            or not any(s.startswith('"Source Path"=') and s.endswith(r'\\宏插件\\导出采购BOM.swp"') for s in macro)
            or not any(s.startswith('"Bitmap Path"=') and s.endswith(r'\\宏插件\\PurchaseBOM.bmp"') for s in macro)
            or qat[10:12] != ['"Btn10"="1,33639"', '"Btn11"="1,33641"']):
        raise ValueError("Missing purchase BOM macro or toolbar binding")
    if not Path("宏插件/导出采购BOM.swp").read_bytes().startswith(bytes.fromhex("d0cf11e0a1b11ae1")):
        raise ValueError("Expected a native SOLIDWORKS VBA project")


def sources():
    tracked = subprocess.check_output(["git", "ls-files", "-z"]).decode("utf-8").split("\0")
    files = {p for p in tracked if p in FIXED or p.partition("/")[0] in LIBRARIES}
    for folder in LIBRARIES:
        if not any(p.startswith(folder + "/") for p in files):
            raise ValueError(f"Empty library: {folder}")
    docs = Path("README.md").read_text(encoding="utf-8")
    images = set(re.findall(r"!\[[^\]]*\]\(([^)]+)\)", docs))
    missing = (REQUIRED | images) - files
    if missing:
        raise ValueError(f"Missing files: {sorted(missing)}")
    for name in files:
        p = Path(name)
        if (p.is_symlink() or not p.is_file() or not p.stat().st_size
                or p.name.lower() in {"thumbs.db", "desktop.ini"} or p.name.startswith("~$")
                or (p.suffix.lower() == ".sldreg" and name != RECIPE)
                or (p.suffix.lower() == ".xlsx" and name != BOOK)):
            raise ValueError(f"Unexpected file: {name}")

    check_properties()
    check_toolbar()
    with ZipFile(BOOK) as book:
        sheets = ET.fromstring(book.read("xl/workbook.xml")).findall(".//{*}sheet")
        if book.testzip() or [s.get("name") for s in sheets] != ["气动元器件", "物料类型编码及ERP填写辅助"]:
            raise ValueError("Invalid purchasing workbook")
    return sorted(files)


def build(version):
    if not re.fullmatch(r"v[0-9]+\.[0-9]+\.[0-9]+", version):
        raise ValueError("Expected vX.Y.Z")
    files = sources()
    output = Path("dist") / f"{ROOT}-{version}.zip"
    output.parent.mkdir(exist_ok=True)
    with ZipFile(output, "w") as archive:
        for name in files:
            # Stable metadata and a single root folder, including on Windows.
            info = ZipInfo(f"{ROOT}/{name}")
            info.create_system = 3
            info.external_attr = 0o100644 << 16
            archive.writestr(info, Path(name).read_bytes(), compress_type=ZIP_DEFLATED)
    with ZipFile(output) as archive:
        for name in files:
            if archive.read(f"{ROOT}/{name}") != Path(name).read_bytes():
                raise ValueError(f"ZIP content mismatch: {name}")
    digest = hashlib.sha256(output.read_bytes()).hexdigest()
    (output.parent / "SHA256SUMS.txt").write_bytes(f"{digest}  {output.name}\n".encode("ascii"))
    print(f"{len(files)} files, {output}, SHA-256 {digest}")


if __name__ == "__main__":
    build(sys.argv[1])
