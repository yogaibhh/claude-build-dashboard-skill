"""Indonesia's 38 provinces as a tile grid, with the names people actually type.

Each province is one square tile placed roughly where it lies on the map (west -> east,
north -> south), so the "map" reads at a glance without a real map chart: Excel, Google
Sheets and LibreOffice can't write or render geographic map charts from a file, but they all
show colored cells.
"""

from __future__ import annotations

import re

# code, official name, grid row, grid column, extra aliases
PROVINCES = [
    ("ACEH", "Aceh", 0, 0, ["nanggroe aceh darussalam", "nad", "di aceh"]),
    ("SUMUT", "Sumatera Utara", 1, 0, ["sumut", "north sumatra", "north sumatera"]),
    ("RIAU", "Riau", 1, 1, []),
    ("KEPRI", "Kepulauan Riau", 1, 2, ["kepri", "riau islands", "kep riau"]),
    ("SUMBAR", "Sumatera Barat", 2, 0, ["sumbar", "west sumatra", "west sumatera"]),
    ("JAMBI", "Jambi", 2, 1, []),
    ("BABEL", "Kepulauan Bangka Belitung", 2, 2,
     ["bangka belitung", "babel", "kep bangka belitung", "bangka belitung islands"]),
    ("BKL", "Bengkulu", 3, 0, []),
    ("SUMSEL", "Sumatera Selatan", 3, 1, ["sumsel", "south sumatra", "south sumatera"]),
    ("LPG", "Lampung", 4, 1, []),
    ("BANTEN", "Banten", 5, 1, []),
    ("DKI", "DKI Jakarta", 5, 2, ["jakarta", "dki", "daerah khusus ibukota jakarta",
                                  "daerah khusus jakarta", "jakarta raya"]),
    ("JABAR", "Jawa Barat", 5, 3, ["jabar", "west java"]),
    ("JATENG", "Jawa Tengah", 5, 4, ["jateng", "central java"]),
    ("DIY", "DI Yogyakarta", 6, 4, ["daerah istimewa yogyakarta", "yogyakarta", "jogja",
                                    "jogjakarta", "diy", "special region of yogyakarta"]),
    ("JATIM", "Jawa Timur", 5, 5, ["jatim", "east java"]),
    ("BALI", "Bali", 5, 6, []),
    ("NTB", "Nusa Tenggara Barat", 5, 7, ["ntb", "west nusa tenggara"]),
    ("NTT", "Nusa Tenggara Timur", 5, 8, ["ntt", "east nusa tenggara"]),
    ("KALBAR", "Kalimantan Barat", 2, 4, ["kalbar", "west kalimantan"]),
    ("KALTENG", "Kalimantan Tengah", 2, 5, ["kalteng", "central kalimantan"]),
    ("KALSEL", "Kalimantan Selatan", 3, 5, ["kalsel", "south kalimantan"]),
    ("KALTIM", "Kalimantan Timur", 2, 6, ["kaltim", "east kalimantan"]),
    ("KALTARA", "Kalimantan Utara", 1, 6, ["kaltara", "north kalimantan"]),
    ("SULUT", "Sulawesi Utara", 1, 9, ["sulut", "north sulawesi"]),
    ("GTLO", "Gorontalo", 1, 8, []),
    ("SULTENG", "Sulawesi Tengah", 2, 8, ["sulteng", "central sulawesi"]),
    ("SULBAR", "Sulawesi Barat", 2, 7, ["sulbar", "west sulawesi"]),
    ("SULSEL", "Sulawesi Selatan", 3, 7, ["sulsel", "south sulawesi"]),
    ("SULTRA", "Sulawesi Tenggara", 3, 8, ["sultra", "southeast sulawesi"]),
    ("MALUT", "Maluku Utara", 1, 10, ["malut", "north maluku"]),
    ("MALUKU", "Maluku", 3, 10, []),
    ("PBD", "Papua Barat Daya", 2, 11, ["southwest papua"]),
    ("PABAR", "Papua Barat", 2, 12, ["west papua", "irian jaya barat"]),
    ("PAPUA", "Papua", 2, 13, []),
    ("PATENG", "Papua Tengah", 3, 12, ["central papua"]),
    ("PAPEG", "Papua Pegunungan", 3, 13, ["highland papua", "papua highlands"]),
    ("PASEL", "Papua Selatan", 4, 13, ["south papua"]),
]
GRID_ROWS, GRID_COLS = 7, 14


def norm(name) -> str:
    s = str(name).lower()
    s = re.sub(r"[.\-_/,]", " ", s)
    s = re.sub(r"\b(provinsi|province|prov)\b", " ", s)
    s = re.sub(r"\bkep\b", "kepulauan", s)
    out: list[str] = []
    prev_single = False
    for tok in s.split():  # "d i yogyakarta" -> "di yogyakarta", "d k i" -> "dki"
        single = len(tok) == 1
        if single and prev_single:
            out[-1] += tok
        else:
            out.append(tok)
        prev_single = single
    return " ".join(out)


ALIASES: dict[str, str] = {}
for _code, _name, _r, _c, _extra in PROVINCES:
    for _a in [_code, _name] + _extra:
        ALIASES[norm(_a)] = _code
        ALIASES[norm(_a).replace("kepulauan ", "kep ")] = _code


def province_code(name) -> str | None:
    """'Jawa Barat', 'JABAR', 'West Java', 'Prov. Jawa Barat' -> 'JABAR'; unknown -> None."""
    if name is None:
        return None
    return ALIASES.get(norm(name))
