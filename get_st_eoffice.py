
from datetime import date
from html.parser import HTMLParser
from pathlib import Path
import getpass
import re
import tkinter as tk
from tkinter import filedialog, messagebox
from urllib.parse import urljoin, urlparse

import requests
from openpyxl import Workbook

# ---------- Input ----------
START_DATE = date.fromisoformat(input("START_DATE (YYYY-MM-DD): ").strip())
END_DATE = date.fromisoformat(input("END_DATE (YYYY-MM-DD): ").strip())

if START_DATE > END_DATE:
    raise ValueError("START_DATE tidak boleh setelah END_DATE")

NAMA = input("Nama: ").strip()
NIP = input("NIP: ").strip()
USERNAME = input("Username SSO: ").strip()
PASSWORD = getpass.getpass("Password SSO (hidden): ")

BASE_URL = "https://eoffice.um.ac.id/"
SSO_HOST = "auth.um.ac.id"
USER_FIELD = "username"
PASS_FIELD = "password"

url = "https://eoffice.um.ac.id/app/serv/staf_surat_masuk.php"

params = {
    "type": "user",
    "sEcho": 1,
    "iColumns": 6,
    "iDisplayStart": 0,
    "iDisplayLength": 200,
    "iSortCol_0": 1,
    "sSortDir_0": "desc",
    "iSortingCols": 1,
    "sSearch": "",
}

headers = {
    "X-Requested-With": "XMLHttpRequest",
}

MONTHS = {
    name: number for number, name in enumerate(
        ("januari", "februari", "maret", "april", "mei", "juni",
         "juli", "agustus", "september", "oktober", "november", "desember"),
        1,
    )
}

session = requests.Session()

session.headers.update({
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
                  "(KHTML, like Gecko) Chrome/120.0 Safari/537.36",
})


# ---------- Login SSO (SAML via SimpleSAMLphp) ----------
class FormParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.forms = []
        self._cur = None

    def handle_starttag(self, tag, attrs):
        a = dict(attrs)

        if tag == "form":
            self._cur = {
                "action": a.get("action", ""),
                "inputs": {}
            }
            self.forms.append(self._cur)

        elif tag == "input" and self._cur is not None and a.get("name"):
            self._cur["inputs"][a["name"]] = a.get("value", "")

    def handle_endtag(self, tag):
        if tag == "form":
            self._cur = None


def parse_forms(html):
    parser = FormParser()
    parser.feed(html)
    return parser.forms


def login(username, password):
    session.cookies.clear()

    resp = session.get(
        BASE_URL,
        timeout=30,
        allow_redirects=True
    )

    if SSO_HOST not in resp.url:
        return True

    forms = [
        f for f in parse_forms(resp.text)
        if PASS_FIELD in f["inputs"]
    ]

    if not forms:
        raise RuntimeError(
            "Form login SSO tidak ditemukan"
        )

    form = forms[0]
    payload = dict(form["inputs"])

    payload[USER_FIELD] = username
    payload[PASS_FIELD] = password

    action = urljoin(
        resp.url,
        form["action"] or resp.url
    )

    resp = session.post(
        action,
        data=payload,
        timeout=30,
        allow_redirects=True
    )

    for _ in range(5):
        forms = [
            f for f in parse_forms(resp.text)
            if "SAMLResponse" in f["inputs"]
        ]

        if not forms:
            break

        form = forms[0]
        action = urljoin(resp.url, form["action"])

        resp = session.post(
            action,
            data=form["inputs"],
            timeout=30,
            allow_redirects=True
        )

    still_login = PASS_FIELD in {
        k for f in parse_forms(resp.text)
        for k in f["inputs"]
    }

    if SSO_HOST in resp.url or still_login:
        raise RuntimeError(
            "Login SSO gagal (username/password salah"
        )

    return True


# ---------- Parsing Tanggal ----------
def parse_tanggal_masuk(value):
    date_text = re.split(
        r"<br\s*/?>",
        value,
        maxsplit=1,
        flags=re.IGNORECASE
    )[0]

    parts = date_text.split()

    if len(parts) != 3 or parts[1].lower() not in MONTHS:
        raise ValueError(
            f"Format tanggal masuk tidak dikenali: {value!r}"
        )

    try:
        return date(
            int(parts[2]),
            MONTHS[parts[1].lower()],
            int(parts[0])
        )

    except ValueError as exc:
        raise ValueError(
            f"Tanggal masuk tidak valid: {value!r}"
        ) from exc


# ---------- Mengambil Data ----------
def fetch_data():
    rows = []

    while True:
        page_params = {
            **params,
            "iDisplayStart": len(rows)
        }

        response = session.get(
            url,
            params=page_params,
            headers=headers,
            timeout=30
        )

        response.raise_for_status()

        try:
            result = response.json()

        except ValueError as exc:
            raise RuntimeError(
                "Respons bukan JSON, sesi login tidak valid"
            ) from exc

        page = result["aaData"]
        total = int(result["iTotalDisplayRecords"])

        if not page and len(rows) < total:
            raise ValueError(
                "Respons kosong"
            )

        rows.extend(page)

        if len(rows) >= total:
            return rows


# ---------- Parser Kegiatan ----------
class KegiatanParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.parts = []
        self.label_depth = 0
        self.labels = []
        self.label_parts = []

    def handle_starttag(self, tag, attrs):
        if self.label_depth:
            self.label_depth += 1

        elif (
            tag == "span"
            and "label" in dict(attrs).get("class", "").split()
        ):
            self.label_depth = 1
            self.label_parts = []

    def handle_endtag(self, tag):
        if self.label_depth:
            self.label_depth -= 1

            if not self.label_depth:
                self.labels.append(
                    "".join(self.label_parts).strip()
                )

        elif tag == "p":
            self.parts.append(" ")

    def handle_data(self, data):
        if not self.label_depth:
            self.parts.append(data)

        else:
            self.label_parts.append(data)


# ---------- Parser Link Surat ----------
class SuratLinkParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.link = None

    def handle_starttag(self, tag, attrs):
        if tag == "a":
            href = dict(attrs).get("href")

            if href and urlparse(href).path.endswith("baca_surat.php"):
                self.link = href


# ---------- Export Excel ----------
def export_excel(data, output_path):
    workbook = Workbook()

    sheet = workbook.active
    sheet.title = "Kegiatan"

    sheet.append([
        "No",
        "NIP",
        "Nama",
        "Kegiatan",
        "Link"
    ])

    number = 0

    for row in data:
        kegiatan = KegiatanParser()
        kegiatan.feed(row[1])

        if not {"Surat Tugas", "Keputusan"}.intersection(kegiatan.labels):
            continue

        if not START_DATE <= parse_tanggal_masuk(row[0]) <= END_DATE:
            continue

        number += 1

        link = SuratLinkParser()
        link.feed(row[5])

        if not link.link:
            raise ValueError(
                f"Link baca surat tidak ditemukan pada baris {number}"
            )

        link_url = urljoin(BASE_URL, link.link)

        sheet.append([
            number,
            NIP,
            NAMA,
            " ".join("".join(kegiatan.parts).split()),
            link_url,
        ])

        for cell in sheet[number + 1][1:]:
            cell.data_type = "s"

        link_cell = sheet.cell(
            row=number + 1,
            column=5
        )

        link_cell.hyperlink = link_url
        link_cell.style = "Hyperlink"

    workbook.save(output_path)

    return number


def pilih_lokasi_simpan():

    root = tk.Tk()
    root.withdraw()

    root.attributes("-topmost", True)

    output_path = filedialog.asksaveasfilename(
        parent=root,
        title="Simpan Laporan Kegiatan",
        initialfile="kegiatan.xlsx",
        defaultextension=".xlsx",
        filetypes=[
            ("Excel Workbook", "*.xlsx"),
            ("Semua File", "*.*")
        ]
    )

    root.destroy()

    if not output_path:
        print("Penyimpanan dibatalkan oleh pengguna.")
        return None

    return Path(output_path)


try:
    print("\nMenghubungkan ke E-Office UM...")

    login(USERNAME, PASSWORD)

    PASSWORD = None

    print("Login SSO berhasil.")

    print("\nMengambil data surat masuk...")

    data = fetch_data()



    output_path = pilih_lokasi_simpan()

    if output_path is None:
        print("Proses ekspor dibatalkan.")
    else:
        count = export_excel(data, output_path)


        print(f"Jumlah kegiatan : {count}")
        print(f"Penyimpanan     : {output_path}")

        # Notifikasi Windows
        root = tk.Tk()
        root.withdraw()
        root.attributes("-topmost", True)

        messagebox.showinfo(
            "Export Berhasil",
            f"File Excel berhasil dibuat!\n\n"
            f"Jumlah kegiatan: {count}\n\n"
            f"Lokasi:\n{output_path}"
        )

        root.destroy()

except requests.exceptions.HTTPError as exc:
    print("\nHTTP ERROR:", exc)

except requests.exceptions.RequestException as exc:
    print("\nKESALAHAN KONEKSI:", exc)

except Exception as exc:
    print("\nPROGRAM GAGAL:")
    print(type(exc).__name__, ":", exc)

finally:
    session.close()
