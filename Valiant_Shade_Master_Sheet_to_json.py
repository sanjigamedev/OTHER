import os
import sys
import json
import time
import math
import shutil
import datetime
import subprocess
import zipfile
import re
from pathlib import Path
from decimal import Decimal

# Windows konsolunda UTF-8 (Türkçe karakter) desteği
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

try:
    import openpyxl
    from openpyxl.utils import get_column_letter
except ImportError:
    print("[!] 'openpyxl' kütüphanesi bulunamadı. Yükleniyor...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "openpyxl"])
    import openpyxl
    from openpyxl.utils import get_column_letter

try:
    import requests
except ImportError:
    print("[!] 'requests' kütüphanesi bulunamadı. Yükleniyor...")
    subprocess.check_call([sys.executable, "-m", "pip", "install", "requests"])
    import requests

# ==============================================================================
# AYARLAR VE SABİTLER
# ==============================================================================
SPREADSHEET_URL = (
    "https://docs.google.com/spreadsheets/d/1qKwtaT_9FOnwiCk5BtCKFJSslYUFdspL0R03AMM34vI"
    "/edit?gid=1512160994#gid=1512160994"
)
SPREADSHEET_ID = "1qKwtaT_9FOnwiCk5BtCKFJSslYUFdspL0R03AMM34vI"
EXPORT_URL = f"https://docs.google.com/spreadsheets/d/{SPREADSHEET_ID}/export?format=xlsx"

# Çalışma dizinleri (proje klasörüne göre dinamik ve taşınabilir)
BASE_DIR = Path(__file__).resolve().parent
OUTPUT_DIR = BASE_DIR.parent / "EXCEL_JSONS"
XLSX_CACHE_FILE = BASE_DIR / "ValiantShadeMasterSheet.xlsx"

# Sahte / şablon formül satırlarında görülen anlamsız metin ve hata değerleri
DUMMY_STRING_VALUES = {
    "-",
    "--",
    "—",
    ".",
    "..",
    "0",
    "1",
    "0.0",
    "1.0",
    "#N/A",
    "#REF!",
    "#VALUE!",
    "#DIV/0!",
    "#NAME?",
    "#NUM!",
    "#NULL!",
    "#ERROR!",
    "#SPILL!",
    "#CALC!",
}


# ==============================================================================
# YARDIMCI FONKSİYONLAR
# ==============================================================================
def is_valid_xlsx(path: Path) -> bool:
    """
    Dosyanın mevcut, bozulmamış ve geçerli bir XLSX (Zip) dosyası olduğunu doğrular.
    """
    if not path.is_file() or path.stat().st_size < 5000:
        return False
    try:
        with zipfile.ZipFile(path, "r") as z:
            if z.testzip() is not None:
                return False
            namelist = z.namelist()
            return "xl/workbook.xml" in namelist or "[Content_Types].xml" in namelist
    except Exception:
        return False


def sanitize_filename(name: str) -> str:
    """
    Windows dosya sisteminde yasaklı karakterleri temizler.
    """
    cleaned = re.sub(r'[\\/*?:"<>|]', "_", str(name)).strip()
    cleaned = cleaned.rstrip(". ")
    return cleaned or "unnamed_sheet"


def download_google_sheet(export_url: str, target_path: Path) -> bool:
    """
    Google Sheets tablosunu XLSX formatında indirir.
    Kısmi veya kesintiye uğramış indirmelerin önbelleği bozmasını engellemek için
    geçici bir dosyaya (.tmp) yazar ve geçerli bir XLSX olduğu doğrulandıktan sonra
    hedef konuma taşır (atomic write).
    """
    print(f"\n[*] Google E-Tablo indiriliyor...")
    print(f"    URL: {export_url}")
    print(f"    Hedef: {target_path}")

    headers = {
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120.0.0.0 Safari/537.36"
        )
    }

    temp_path = target_path.with_suffix(".tmp")
    if temp_path.exists():
        try:
            temp_path.unlink()
        except Exception:
            pass

    t0 = time.time()

    # 1. Requests ile stream indirme
    try:
        with requests.get(export_url, headers=headers, stream=True, timeout=120) as resp:
            resp.raise_for_status()
            total_bytes = 0
            with open(temp_path, "wb") as f:
                for chunk in resp.iter_content(chunk_size=65536):
                    if chunk:
                        f.write(chunk)
                        total_bytes += len(chunk)
                        mb = total_bytes / (1024 * 1024)
                        print(f"\r    [+] İndirilen: {mb:.2f} MB", end="", flush=True)

        elapsed = time.time() - t0
        if is_valid_xlsx(temp_path):
            if target_path.exists():
                try:
                    target_path.unlink()
                except Exception:
                    pass
            temp_path.replace(target_path)
            print(f"\n[✔] İndirme başarılı ({target_path.stat().st_size / (1024*1024):.2f} MB, {elapsed:.1f} sn).")
            return True
        else:
            print(f"\n[!] 'requests' ile indirilen dosya geçerli bir XLSX arşivi değil.")
    except Exception as err:
        print(f"\n[!] 'requests' ile indirme başarısız ({err}). Alternatif yöntem deneniyor...")

    # 2. Curl alternatifi (curl.exe sistemde varsa)
    if shutil.which("curl"):
        if temp_path.exists():
            try:
                temp_path.unlink()
            except Exception:
                pass
        cmd = ["curl", "-L", export_url, "-o", str(temp_path)]
        proc = subprocess.run(cmd, stdout=subprocess.PIPE, stderr=subprocess.PIPE)
        if proc.returncode == 0 and is_valid_xlsx(temp_path):
            if target_path.exists():
                try:
                    target_path.unlink()
                except Exception:
                    pass
            temp_path.replace(target_path)
            print(f"[✔] 'curl' ile indirme tamamlandı ({target_path.stat().st_size / (1024*1024):.2f} MB).")
            return True

    # Geçici artık dosyayı temizle
    if temp_path.exists():
        try:
            temp_path.unlink()
        except Exception:
            pass

    # 3. Mevcut sağlam yerel dosya varsa onu kullan
    if is_valid_xlsx(target_path):
        print(f"[!] İndirme başarısız ancak sağlam yerel önbellek kullanılacak: {target_path} ({target_path.stat().st_size / (1024*1024):.2f} MB)")
        return True

    print(f"[✖] Hata: E-tablo indirilemedi ve geçerli bir yerel dosya bulunamadı!")
    return False


def clean_cell_value(val):
    """
    Hücre değerini JSON uyumlu temiz bir veri tipine dönüştürür.
    Date, Time, Float (NaN/Inf), Bool ve Hata kodlarını güvenle işler.
    """
    if val is None:
        return None

    # Python'da bool, int'in alt sınıfıdır; int kontrolünden önce yapılmalı
    if isinstance(val, bool):
        return val

    # Tarih / Saat formatları
    if isinstance(val, (datetime.datetime, datetime.date)):
        if isinstance(val, datetime.datetime) and (val.hour != 0 or val.minute != 0 or val.second != 0):
            return val.strftime("%Y-%m-%d %H:%M:%S")
        return val.strftime("%Y-%m-%d")

    if isinstance(val, datetime.time):
        return val.strftime("%H:%M:%S")

    if isinstance(val, datetime.timedelta):
        return str(val)

    # Sayısal değerler
    if isinstance(val, Decimal):
        if val % 1 == 0:
            return int(val)
        return float(round(val, 4))

    if isinstance(val, float):
        if math.isnan(val) or math.isinf(val):
            return None
        if val.is_integer():
            return int(val)
        return round(val, 4)

    if isinstance(val, int):
        return val

    # Metin değerleri
    if isinstance(val, str):
        cleaned = val.strip()
        if cleaned in DUMMY_STRING_VALUES:
            if cleaned in ("-", "--", "—", ".", "..", "0", "1", "0.0", "1.0"):
                return cleaned
            return None
        return cleaned

    # Bilinmeyen tipler için JSON çökmelerini önleyen dize dönüşümü
    return str(val)


def count_header_texts_and_numbers(row):
    """
    Satırdaki metin başlıkları ve sayısal verileri sayarak başlık uygunluğunu puanlar.
    """
    text_count = 0
    num_count = 0
    for c in row:
        if c is None:
            continue
        if isinstance(c, (int, float)) and not isinstance(c, bool):
            num_count += 1
        elif isinstance(c, (datetime.datetime, datetime.date, datetime.time)):
            num_count += 1
        elif isinstance(c, str):
            s = c.strip()
            if not s or s in DUMMY_STRING_VALUES:
                continue
            if len(s) > 80:
                continue
            try:
                float(s.replace(",", "."))
                num_count += 1
                continue
            except ValueError:
                pass
            text_count += 1
    return text_count, num_count


def find_best_header_row_index(trimmed_rows):
    """
    Tablo için en uygun başlık satırını tespit eder.
    Bazı sayfalarda (örn. Muhasebe, Envanter) 1. satır özet/KPI veya not satırıdır;
    gerçek sütun başlıkları 2. satırda yer alır.
    """
    start_idx = 0
    while start_idx < len(trimmed_rows) and not any(
        c is not None and str(c).strip() != "" for c in trimmed_rows[start_idx]
    ):
        start_idx += 1

    if start_idx >= len(trimmed_rows):
        return start_idx

    # 1. satır ile 2. satırı kıyasla
    if start_idx + 1 < len(trimmed_rows):
        t0, n0 = count_header_texts_and_numbers(trimmed_rows[start_idx])
        t1, n1 = count_header_texts_and_numbers(trimmed_rows[start_idx + 1])
        # Eğer start_idx satırında çok az metin varsa veya sayılar baskınsa,
        # ancak bir sonraki satır belirgin biçimde zengin sütun başlığı içeriyorsa:
        if (t0 <= 4 or n0 > t0) and (t1 >= 7 and t1 > t0 * 1.5 and n1 <= 2):
            return start_idx + 1

    return start_idx


def generate_unique_headers(header_row, max_col: int):
    """
    Sütun başlıklarını üretir:
    - Boş, sayısal veya uzun not içeren başlıklar için 'column_<Harf>' (örn. column_A, column_F)
    - Mükerrer başlıklar için 'Başlık_2', 'Başlık_3' şeklinde tekilleştirme
    - Satır sonu ve fazla boşluk karakterlerini temizler
    """
    headers = []
    seen = {}
    for idx in range(max_col):
        cell_val = header_row[idx] if idx < len(header_row) else None
        col_letter = get_column_letter(idx + 1)

        if cell_val is None:
            base_name = f"column_{col_letter}"
        else:
            val_str = str(cell_val).strip()
            is_num = False
            if isinstance(cell_val, (int, float)) and not isinstance(cell_val, bool):
                is_num = True
            else:
                try:
                    float(val_str.replace(",", "."))
                    is_num = True
                except ValueError:
                    pass

            if (
                not val_str
                or is_num
                or len(val_str) > 80
                or val_str in DUMMY_STRING_VALUES
            ):
                base_name = f"column_{col_letter}"
            else:
                base_name = " ".join(val_str.split())

        if base_name in seen:
            seen[base_name] += 1
            unique_name = f"{base_name}_{seen[base_name]}"
            while unique_name in seen:
                seen[base_name] += 1
                unique_name = f"{base_name}_{seen[base_name]}"
        else:
            seen[base_name] = 1
            unique_name = base_name

        headers.append(unique_name)
    return headers


def is_dummy_formula_row(row):
    """
    Google Sheets'te formüllerin aşağı çekilmesi sonucu oluşan
    boş/sahte satırları (0, 1, 0.0, 1.0, #N/A, -, . vb.) tespit eder.
    """
    meaningful_cells = []
    for c in row:
        if c is None:
            continue
        if isinstance(c, bool):
            meaningful_cells.append(c)
            continue
        if isinstance(c, (datetime.datetime, datetime.date, datetime.time)):
            meaningful_cells.append(c)
            continue
        if isinstance(c, (int, float)):
            if c not in (0, 1, 0.0, 1.0):
                meaningful_cells.append(c)
            continue
        if isinstance(c, str):
            s = c.strip()
            if s != "" and s not in DUMMY_STRING_VALUES:
                meaningful_cells.append(s)

    return len(meaningful_cells) == 0


def process_envanter_rows(raw_rows):
    """
    'Envanter' sayfası için özel dikey blok parser'ı.
    Bu sayfa soldan sağa tek bir tablo değildir; yan yana duran bağımsız bloklardır:
    1. Ödenekler (A-B sütunları, satır 2'den itibaren)
    2. Envanter (D-K sütunları, satır 3'ten itibaren)
    3. Kalıcı Envanter (M-Q sütunları, satır 3'ten itibaren)
    4. Shadow Envanter (S-U sütunları, satır 3'ten itibaren)
    """
    # 1. Ödenekler (A-B)
    odenekler = []
    for r in raw_rows[1:]:
        if len(r) > 0 and r[0] is not None and str(r[0]).strip() != "":
            karakter = clean_cell_value(r[0])
            if karakter in ("Ödenek (SP)", "Karakter", "Oyuncu"):
                continue
            sp = clean_cell_value(r[1]) if len(r) > 1 else None
            odenekler.append({
                "Karakter": karakter,
                "Ödenek (SP)": sp
            })

    # 2. Envanter (D-K)
    envanter = []
    for r in raw_rows[2:]:
        if len(r) > 3 and r[3] is not None and str(r[3]).strip() != "":
            esya = clean_cell_value(r[3])
            if esya in ("Envanter", "Eşya") or len(str(esya)) > 100:
                continue
            envanter.append({
                "Eşya": esya,
                "Quality": clean_cell_value(r[4]) if len(r) > 4 else None,
                "Tip": clean_cell_value(r[5]) if len(r) > 5 else None,
                "Adet": clean_cell_value(r[6]) if len(r) > 6 else None,
                "Birim Fiyatı": clean_cell_value(r[7]) if len(r) > 7 else None,
                "Tutarı": clean_cell_value(r[8]) if len(r) > 8 else None,
                "Ederi": clean_cell_value(r[9]) if len(r) > 9 else None,
                "Alım": clean_cell_value(r[10]) if len(r) > 10 else None,
            })

    # 3. Kalıcı Envanter (M-Q)
    kalici = []
    for r in raw_rows[2:]:
        if len(r) > 12 and r[12] is not None and str(r[12]).strip() != "":
            esya = clean_cell_value(r[12])
            if esya in ("Kalıcı Envanter", "Eşya") or len(str(esya)) > 100:
                continue
            kalici.append({
                "Eşya": esya,
                "Adet": clean_cell_value(r[13]) if len(r) > 13 else None,
                "Birim Fiyatı": clean_cell_value(r[14]) if len(r) > 14 else None,
                "Tutarı": clean_cell_value(r[15]) if len(r) > 15 else None,
                "Ederi": clean_cell_value(r[16]) if len(r) > 16 else None,
            })

    # 4. Shadow Envanter (S-U)
    shadow = []
    for r in raw_rows[2:]:
        if len(r) > 18 and r[18] is not None and str(r[18]).strip() != "":
            esya = clean_cell_value(r[18])
            if esya in ("Shadow Envanter", "Eşya") or len(str(esya)) > 100:
                continue
            shadow.append({
                "Eşya": esya,
                "Adet": clean_cell_value(r[19]) if len(r) > 19 else None,
                "Büyüklük": clean_cell_value(r[20]) if len(r) > 20 else None,
            })

    return {
        "Ödenekler": odenekler,
        "Envanter": envanter,
        "Kalıcı Envanter": kalici,
        "Shadow Envanter": shadow,
    }


def process_gorev_raporlari_rows(raw_rows):
    """
    'Görev Raporları' sayfası için özel temizleme ve yapılandırma.
    - Sütun A (index 0): Görev adı
    - Sütun B (index 1): Tarih
    - Sütun C (index 2): MQ
    - Sütun D (index 3): Level
    - Sütun E (index 4): XP
    - Sütun F (index 5): column_F (Onay / Depo Muafiyet)
    - Sütun G (index 6): Lonca
    - Sütun H (index 7): Depo
    - Sütun I (index 8): Rapor
    - Sütun J (index 9): Ek
    - Sütun K (index 10): Ortalama
    - L-AK arası (index 11-36): Gizli 26 adet Ortalama kopyası atlanır.
    - Sütun AL (index 37): Oyuncu
    - Sütun AM (index 38): GM
    - Sütun AN (index 39): Raporlayan
    - Sütun AO-BG (index 40-58): Diğer Oyuncular (boşluklar elenir, dizi olarak toplanır)
    - Sütun BT (index 71): Formül sonucu
    - Sütun BU+ (index 72+): Ayrı 2.0 dosyasına kaydedilir.
    - Görev adı boş olan sahte/şablon satırlar elenir.
    """
    records = []
    for r in raw_rows[1:]:
        if not r or len(r) == 0:
            continue
        task_name = clean_cell_value(r[0]) if len(r) > 0 else None
        if not task_name:
            continue

        other_players = []
        for c in range(40, min(59, len(r))):
            p = clean_cell_value(r[c])
            if p and p not in other_players:
                other_players.append(p)

        row_obj = {
            "Görev adı": task_name,
            "Tarih": clean_cell_value(r[1]) if len(r) > 1 else None,
            "MQ": clean_cell_value(r[2]) if len(r) > 2 else None,
            "Level": clean_cell_value(r[3]) if len(r) > 3 else None,
            "XP": clean_cell_value(r[4]) if len(r) > 4 else None,
            "column_F": clean_cell_value(r[5]) if len(r) > 5 else None,
            "Lonca": clean_cell_value(r[6]) if len(r) > 6 else None,
            "Depo": clean_cell_value(r[7]) if len(r) > 7 else None,
            "Rapor": clean_cell_value(r[8]) if len(r) > 8 else None,
            "Ek": clean_cell_value(r[9]) if len(r) > 9 else None,
            "Ortalama": clean_cell_value(r[10]) if len(r) > 10 else None,
            "Oyuncu": clean_cell_value(r[37]) if len(r) > 37 else None,
            "GM": clean_cell_value(r[38]) if len(r) > 38 else None,
            "Raporlayan": clean_cell_value(r[39]) if len(r) > 39 else None,
            "Diğer Oyuncular": other_players,
            "BT": clean_cell_value(r[71]) if len(r) > 71 else None,
        }
        records.append(row_obj)
    return records


def process_gorev_raporlari_continuation_rows(raw_rows, formula_rows):
    """
    'Görev Raporları' sayfasında BU sütunundan sonraki hücreleri,
    sütun harflerini koruyarak ve varsa formül ile hesaplanmış değeri birlikte kaydeder.
    """
    records = []
    for row_idx, row in enumerate(raw_rows):
        formula_row = formula_rows[row_idx] if row_idx < len(formula_rows) else []
        row_obj = {"Satır": row_idx + 1}

        for col_idx in range(72, max(len(row), len(formula_row))):
            value = row[col_idx] if col_idx < len(row) else None
            formula = formula_row[col_idx] if col_idx < len(formula_row) else None
            col_name = get_column_letter(col_idx + 1)

            if isinstance(formula, str) and formula.startswith("="):
                row_obj[col_name] = {
                    "Formül": formula,
                    "Değer": clean_cell_value(value),
                }
            elif value is not None and str(value).strip() != "":
                row_obj[col_name] = clean_cell_value(value)

        if len(row_obj) > 1:
            records.append(row_obj)

    return records


def process_player_xp_tracker_rows(raw_rows):
    """
    'Player XP Tracker' sayfasındaki yan yana iki tabloyu (B..N ve P..V)
    boş O sütununu atlayarak ayrı listeler halinde ayırır.
    """
    if not raw_rows:
        return {"Aktif": [], "KIA_MIA": []}

    header_row = raw_rows[0]
    left_headers = generate_unique_headers(header_row[1:14], 13)
    right_headers = generate_unique_headers(header_row[15:22], 7)

    active_records = []
    inactive_records = []

    for r in raw_rows[1:]:
        left_slice = [r[i] if i < len(r) else None for i in range(1, 14)]
        if not is_dummy_formula_row(left_slice):
            left_obj = {
                col_name: clean_cell_value(left_slice[idx])
                for idx, col_name in enumerate(left_headers)
            }
            if any(v is not None and v != "" for v in left_obj.values()):
                active_records.append(left_obj)

        right_slice = [r[i] if i < len(r) else None for i in range(15, 22)]
        if not is_dummy_formula_row(right_slice):
            right_obj = {
                col_name: clean_cell_value(right_slice[idx])
                for idx, col_name in enumerate(right_headers)
            }
            if any(v is not None and v != "" for v in right_obj.values()):
                inactive_records.append(right_obj)

    return {"Aktif": active_records, "KIA_MIA": inactive_records}


def process_workbook_to_jsons(xlsx_path: Path, output_dir: Path):
    """
    Excel dosyasındaki tüm sayfaları ayrıştırıp her sayfayı kendi adında JSON olarak kaydeder.
    """
    output_dir.mkdir(parents=True, exist_ok=True)
    print(f"\n[*] Excel sayfaları JSON'a dönüştürülüyor...")
    print(f"    Kayıt Klasörü: {output_dir}\n")

    wb = openpyxl.load_workbook(xlsx_path, data_only=True, read_only=True)
    wb_formulas = openpyxl.load_workbook(xlsx_path, data_only=False, read_only=True)
    sheet_names = wb.sheetnames
    print(f"[*] Toplam Sayfa Sayısı: {len(sheet_names)}")

    results = []

    for idx, sheet_name in enumerate(sheet_names, start=1):
        ws = wb[sheet_name]
        raw_rows = [list(r) for r in ws.iter_rows(values_only=True)]

        # Sayfadaki en son dolu sütunu belirle
        max_col = 0
        for r in raw_rows:
            for c_idx, val in enumerate(r):
                if val is not None and str(val).strip() != "":
                    max_col = max(max_col, c_idx + 1)

        safe_filename = sanitize_filename(sheet_name)
        out_path = output_dir / f"{safe_filename}.json"

        # 'Envanter' sayfası için özel dikey blok ayrıştırma
        if sheet_name == "Envanter":
            data_dict = process_envanter_rows(raw_rows)
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(data_dict, f, ensure_ascii=False, indent=2, default=str)
            file_size = out_path.stat().st_size
            total_items = sum(len(v) for v in data_dict.values())
            results.append((sheet_name, 4, total_items, file_size))
            size_str = f"{file_size / 1024:.1f} KB" if file_size < 1024 * 1024 else f"{file_size / (1024*1024):.2f} MB"
            print(f"  [{idx:02d}/{len(sheet_names):02d}] {sheet_name:<20} -> {4:>2} tablo, {total_items:>5} kayıt ({size_str}) [Özel Dikey Format]")
            continue

        # 'Player XP Tracker' sayfası için özel düzenleme (yan yana iki ayrı tablo, O sütunu boş)
        if sheet_name == "Player XP Tracker":
            data_dict = process_player_xp_tracker_rows(raw_rows)
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(data_dict, f, ensure_ascii=False, indent=2, default=str)
            file_size = out_path.stat().st_size
            total_items = sum(len(v) for v in data_dict.values())
            results.append((sheet_name, 20, total_items, file_size))
            size_str = f"{file_size / 1024:.1f} KB" if file_size < 1024 * 1024 else f"{file_size / (1024*1024):.2f} MB"
            print(f"  [{idx:02d}/{len(sheet_names):02d}] {sheet_name:<20} -> {2:>2} tablo, {total_items:>5} kayıt ({size_str}) [Özel Yan Yana Format]")
            continue

        # 'Görev Raporları' sayfası için özel düzenleme
        if sheet_name == "Görev Raporları":
            records = process_gorev_raporlari_rows(raw_rows)
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump(records, f, ensure_ascii=False, indent=2, default=str)
            file_size = out_path.stat().st_size
            results.append((sheet_name, 16, len(records), file_size))
            size_str = f"{file_size / 1024:.1f} KB" if file_size < 1024 * 1024 else f"{file_size / (1024*1024):.2f} MB"
            print(f"  [{idx:02d}/{len(sheet_names):02d}] {sheet_name:<20} -> {16:>2} sütun, {len(records):>5} satır ({size_str}) [Özel Format]")

            formula_rows = [
                list(r)
                for r in wb_formulas[sheet_name].iter_rows(values_only=True)
            ]
            continuation_records = process_gorev_raporlari_continuation_rows(
                raw_rows, formula_rows
            )
            continuation_name = f"{sheet_name} 2.0"
            continuation_path = output_dir / f"{sanitize_filename(continuation_name)}.json"
            with open(continuation_path, "w", encoding="utf-8") as f:
                json.dump(continuation_records, f, ensure_ascii=False, indent=2, default=str)
            continuation_size = continuation_path.stat().st_size
            results.append((continuation_name, 7, len(continuation_records), continuation_size))
            continuation_size_str = (
                f"{continuation_size / 1024:.1f} KB"
                if continuation_size < 1024 * 1024
                else f"{continuation_size / (1024*1024):.2f} MB"
            )
            print(
                f"  [{idx:02d}/{len(sheet_names):02d}] {continuation_name:<20} "
                f"-> {7:>2} sütun, {len(continuation_records):>5} satır "
                f"({continuation_size_str}) [BU sonrası]"
            )
            continue

        # Tamamen boş sayfa kontrolü
        if max_col == 0 or not raw_rows:
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump([], f, ensure_ascii=False, indent=2)
            results.append((sheet_name, 0, 0, out_path.stat().st_size))
            print(f"  [{idx:02d}/{len(sheet_names):02d}] {sheet_name} -> 0 sütun, 0 satır (Boş)")
            continue

        # Satırları max_col boyutuna normalize et
        trimmed_rows = [
            r[:max_col] + [None] * max(0, max_col - len(r))
            for r in raw_rows
        ]

        # En uygun başlık satırını bul
        header_idx = find_best_header_row_index(trimmed_rows)

        if header_idx >= len(trimmed_rows):
            with open(out_path, "w", encoding="utf-8") as f:
                json.dump([], f, ensure_ascii=False, indent=2)
            results.append((sheet_name, 0, 0, out_path.stat().st_size))
            print(f"  [{idx:02d}/{len(sheet_names):02d}] {sheet_name} -> 0 satır")
            continue

        # Başlıkları oluştur
        header_row = trimmed_rows[header_idx]
        headers = generate_unique_headers(header_row, max_col)

        # Veri satırlarını filtrele ve objelere dönüştür
        data_rows = trimmed_rows[header_idx + 1 :]
        records = []
        for r in data_rows:
            if is_dummy_formula_row(r):
                continue

            row_obj = {}
            for col_idx, col_name in enumerate(headers):
                val = r[col_idx] if col_idx < len(r) else None
                row_obj[col_name] = clean_cell_value(val)

            # Sadece en az 1 anlamlı alanı olan kayıtları kaydet
            if any(v is not None and v != "" for v in row_obj.values()):
                records.append(row_obj)

        # JSON olarak kaydet
        with open(out_path, "w", encoding="utf-8") as f:
            json.dump(records, f, ensure_ascii=False, indent=2, default=str)

        file_size = out_path.stat().st_size
        results.append((sheet_name, len(headers), len(records), file_size))
        size_str = f"{file_size / 1024:.1f} KB" if file_size < 1024 * 1024 else f"{file_size / (1024*1024):.2f} MB"
        print(f"  [{idx:02d}/{len(sheet_names):02d}] {sheet_name:<20} -> {len(headers):>2} sütun, {len(records):>5} satır ({size_str})")

    wb.close()
    wb_formulas.close()
    return results


# ==============================================================================
# ANA ÇALIŞTIRMA BLOĞU
# ==============================================================================
def main():
    print("=" * 70)
    print("      GOOGLE SHEETS -> JSON DÖNÜŞTÜRÜCÜ (EXCEL_TO_JSON)")
    print("=" * 70)

    force_download = "--force" in sys.argv or "--force-download" in sys.argv

    # 1. Her çalıştırmada en güncel Google E-Tablo dışa aktarımını al.
    # İndirme başarısız olursa download_google_sheet geçerli önbelleği kullanır.
    if force_download:
        print("[*] Zorunlu yenileme istendi.")
    ok = download_google_sheet(EXPORT_URL, XLSX_CACHE_FILE)
    if not ok and not is_valid_xlsx(XLSX_CACHE_FILE):
        print("[✖] E-Tablo indirilemedi ve geçerli bir yerel dosya bulunamadı. İşlem durduruldu.")
        return

    # 2. Excel dosyalarını ayrıştırıp EXCEL_JSONS klasörüne kaydet
    t_start = time.time()
    results = process_workbook_to_jsons(XLSX_CACHE_FILE, OUTPUT_DIR)
    total_time = time.time() - t_start

    # 3. Özet Raporu Göster
    print("\n" + "=" * 70)
    print("                      İŞLEM ÖZETİ")
    print("=" * 70)
    print(f"{'Sayfa Adı':<25} {'Sütun':<8} {'Satır':<10} {'Boyut':<12} {'Dosya'}")
    print("-" * 70)
    total_rows = 0
    total_bytes = 0
    for sheet_name, cols, rows, size in results:
        total_rows += rows
        total_bytes += size
        size_display = f"{size / 1024:.1f} KB" if size < 1024 * 1024 else f"{size / (1024*1024):.2f} MB"
        safe_name = sanitize_filename(sheet_name)
        print(f"{sheet_name:<25} {cols:<8} {rows:<10} {size_display:<12} {safe_name}.json")

    total_size_display = (
        f"{total_bytes / 1024:.1f} KB"
        if total_bytes < 1024 * 1024
        else f"{total_bytes / (1024*1024):.2f} MB"
    )
    print("-" * 70)
    print(f"TOPLAM: {len(results)} Sayfa | {total_rows} Satır | {total_size_display}")
    print(f"Kayıt Yeri: {OUTPUT_DIR}")
    print(f"Tamamlanma Süresi: {total_time:.2f} saniye")
    print("=" * 70)
    print("[✔] Bütün sayfalar başarıyla EXCEL_JSONS klasörüne kaydedildi!\n")


if __name__ == "__main__":
    main()
