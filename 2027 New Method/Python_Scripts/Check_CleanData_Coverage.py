"""Compare the master instrument list with symbol worksheet names in Clean Data.

Read-only: no workbook is opened in Excel or modified. Python standard library only.
"""

import argparse
from pathlib import Path
import re
import sys
from xml.etree import ElementTree as ET
from zipfile import ZipFile

DEFAULT_FOLDER = Path(
    r"C:\Users\micha\git-projects\backtesting\2027 New Method\1. Clean Data"
)

MASTER_LIST = """
BNDX
VTEB
VMBS
VGLT
BND
VWOB
VTC
VCLT
SCHZ
SCHQ
SCYB
IBHJ
USIG
FALN
CMF
IGLB
MUB
HYG
EMB
ICVT
USHY
TLT
AGG
LQD
IUSB
PFF
MBB
IBMR
IBMS
IBMQ
IBMP
IBMT
IBTK
IBTL
IBTH
IBTJ
IBTI
IBDV
IBDW
IBDS
IBDU
IBDT
IBHG
IBDX
IBCA
IBDY
IBDZ
IBHH
IBHI
IBHL
IBHK
HYLB
BWX
SPMB
SPAB
SPTL
SPLB
SPBO
TFI
SPHY
SRLN
CWB
JNK
VTEC
EMLC
ANGL
PFFD
BBAG
BBCB
JPMB
BBHY
BBSB
BBLB
BBIB
CORP
IBMO
IBHF
IBDR
GOOG
GOOGL
BF A
BF B
MOG A
MOG B
SCHH
SCHE
FNDE
FTXR
FGM
EWG
EWL
IBLC
INDA
EZU
IEZ
IYW
ITA
IBB
ICF
IYT
SOXX
ITB
IYC
IYZ
IEV
IYH
EWJ
IYJ
IYE
IAT
EWC
IEUR
EWA
EWU
MCHI
IEO
IYK
IYF
IDGT
USRT
IDU
EEM
EWZ
IYM
IYR
EWW
IEMG
IBAT
IHE
EWT
EWY
AVEM
VCR
VDE
VFH
VHT
VIS
VAW
VDC
VGT
VOX
VPU
VWO
VGK
FLAU
FLBR
FLCH
FLIN
FLJP
FLMX
FLKR
FLTW
FLGB
FMAT
FCOM
FDIS
FENY
FSTA
FNCL
FHLC
FIDU
FREL
FTEC
FUTY
BBH
OIH
SMH
PPA
BKLN
KBWB
BSCA
BSCR
BSCS
BSCT
BSCU
BSCV
BSCW
BSCX
BSCY
BSCZ
PCY
BSJR
BSJS
BSJT
BSJU
BSJV
BSJW
BSJX
BSJY
PKB
BSMA
BSMR
BSMS
BSMT
BSMU
BSMV
BSMW
BSMY
BSMZ
BSSX
PXE
PJP
PGX
BSGR
BSGT
BSTS
BSTU
BSTV
VNQ
FEZ
KBE
KRE
SPEM
XLB
XLC
XLE
XLF
XLI
XLK
XLP
XLRE
XLV
XLY
XLU
KIE
XAR
XBI
XES
XHB
XHE
XHS
XME
XNTK
XOP
XPH
XRT
XSD
XSW
XTL
XTN
BBCA
BBEM
BBEU
BBJP
BBRE
BSCQ
BSJQ
BSMQ
IAGG
IGOV
LEMB
BATRA
BATRK
BRK A
BRK B
FOX
FOXA
FWONA
FWONB
FWONK
GLIBA
GLIBK
LBTYA
LBTYK
LEN
LEN B
LILA
LILAK
LLYVA
LLYVK
NWS
NWSA
UA
UAA
Z
ZG
HEI
HEI A
"""


def normalize(symbol):
    """Treat BRK A, BRK.A, BRK_A and BRK-A as the same share class.

    Preserve separate symbols such as BRK A vs BRK B, and FOX vs FOXA.
    """
    symbol = symbol.strip().upper()
    match = re.fullmatch(r"([A-Z]+)[ ._-]+([A-Z])", symbol)
    return f"{match[1]} {match[2]}" if match else symbol


def local_name(tag):
    return tag.rsplit("}", 1)[-1]


def worksheet_names(path):
    """Read the workbook's worksheet names directly from its XML metadata."""
    with ZipFile(path) as z:
        root = ET.fromstring(z.read("xl/workbook.xml"))
        rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
        worksheet_ids = {
            rel.get("Id")
            for rel in rels
            if rel.get("Type", "").endswith("/worksheet")
        }
        names = []
        for sheet in root.iter():
            if local_name(sheet.tag) != "sheet":
                continue
            rid = next(
                (value for key, value in sheet.attrib.items()
                 if local_name(key) == "id"), None
            )
            if rid in worksheet_ids:
                names.append(sheet.attrib["name"])
        if not names:
            raise ValueError("No worksheet names found")
        return names


def in_scope(p):
    return (
        p.is_file()
        and p.suffix.lower() in {".xlsx", ".xlsm", ".xlsb", ".xls"}
        and not p.name.startswith("~$")
        and not p.stem.casefold().startswith("aaa_cleandata_template")
    )


def main():
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--folder", type=Path, default=DEFAULT_FOLDER,
                        help="Folder to audit (default: your 1. Clean Data folder)")
    parser.add_argument("--details", action="store_true",
                        help="Also print each found symbol and its workbook(s)")
    args = parser.parse_args()
    folder = args.folder.expanduser().resolve()
    if not folder.is_dir():
        parser.error(f"Folder not found: {folder}")

    # Retain original spellings for the reports and de-duplicate by normalized key.
    master = {}
    for symbol in MASTER_LIST.splitlines():
        if symbol.strip():
            master.setdefault(normalize(symbol), symbol.strip())
    files = sorted((p for p in folder.iterdir() if in_scope(p)),
                   key=lambda p: p.name.casefold())
    found = {symbol: set() for symbol in master}
    failures = []
    scanned = 0
    for p in files:
        try:
            if p.suffix.lower() not in {".xlsx", ".xlsm"}:
                raise ValueError("Legacy/binary Excel format not supported")
            names = worksheet_names(p)
            for sheet in names:
                key = normalize(sheet)
                if key in master:
                    found[key].add(p.name)
            scanned += 1
        except Exception as exc:
            failures.append((p.name, str(exc)))

    missing = sorted(
        (label for key, label in master.items() if not found[key]),
        key=str.casefold,
    )
    print(f"Folder: {folder}")
    print(f"Workbooks scanned: {scanned}")
    print(f"Master list symbols: {len(master)}")
    print(f"Found: {len(master) - len(missing)}")
    print(f"Not found: {len(missing)}")
    if failures or not scanned:
        print("\nWARNING: Audit incomplete; missing symbols are provisional.")
        for name, why in failures:
            print(f"  {name}: {why}")
    print("\nSYMBOLS NOT FOUND IN ANY SCANNED WORKBOOK")
    print("\n".join(missing) if missing else "None")
    if args.details:
        print("\nFOUND SYMBOLS AND WORKBOOKS")
        for key in sorted(master, key=lambda k: master[k].casefold()):
            if found[key]:
                print(f"{master[key]}: {', '.join(sorted(found[key]))}")
    return 1 if failures or not scanned else 0


if __name__ == "__main__":
    sys.exit(main())
