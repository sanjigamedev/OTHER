from pathlib import Path
import sys
import time
import json
import datetime
import base64
import paramiko

# Windows konsolunda UTF-8 (Türkçe ve PM2 tablo karakterleri) desteği
if sys.platform == "win32":
    try:
        sys.stdout.reconfigure(encoding="utf-8")
        sys.stderr.reconfigure(encoding="utf-8")
    except Exception:
        pass

# ==============================================================================
# SUNUCU & PROJE AYARLARI
# ==============================================================================
HOST = "158.51.78.172"
PORT = 22
USERNAME = "root"
PASSWORD = "lCz3v29Eu0"

# GitHub SSH Anahtarı Parolası
GIT_PASSPHRASE = "erdem_S4NJ1"

# 1. Proje: PATHGM (MonsterDB)
PATHGM_REPO_DIR = "/var/www/PATHGM"
PATHGM_DATA_DIR = "/var/www/PATHGM/data"
PM2_APP_MONSTERDB = "MonsterDB"
SSL_CERT_MONSTERDB = "158.51.78.172"

# 2. Proje: Valiant-Shade-Web (ValiantShadeWeb)
VALIANT_REPO_DIR = "/var/www/Valiant-Shade-Web"
PM2_APP_VALIANTSHADE = "ValiantShadeWeb"
SSL_CERT_VALIANTSHADE = "valiantshade.com"

# Yerel İndirme / Yedek Klasörü (MonsterDB JSON verileri için)
DOWNLOAD_DIR = Path(r"C:\Users\erdem\Desktop\JSON\W_Yedek")

# Valiant Shade Web - Canlı Sayfa Verileri İndirme Klasörü
VALIANT_DATA_DIR = Path(r"C:\Users\erdem\Desktop\PROJECTS\Valiant-Shade-Web")

# PostgreSQL Bağlantı Bilgileri (Valiant Shade Web)
VSW_DB_NAME = "valiant-shade-web"
VSW_DB_USER = "vswAdmin"
VSW_DB_PASS = "123456"

# İndirilecek 4 ana veri dosyası
TARGET_FILES = [
    "custom_monsters.json",
    "folders.json",
    "sessions.json",
    "users.json",
]


def create_ssh_client():
    """SSH istemcisi oluşturur ve sunucuya bağlanır."""
    client = paramiko.SSHClient()
    client.set_missing_host_key_policy(paramiko.AutoAddPolicy())
    print(f"\n[+] {HOST} sunucusuna bağlanılıyor...")
    client.connect(
        hostname=HOST,
        port=PORT,
        username=USERNAME,
        password=PASSWORD,
        timeout=15,
    )
    print(f"[✔] Bağlantı başarılı! (Kullanıcı: {USERNAME})")
    return client


def run_ssh_command(ssh, command, title=None):
    """
    SSH üzerinde komut çalıştırır ve çıktıyı gerçek zamanlı (stream) ekrana yazar.
    """
    if title:
        print(f"\n{'='*65}")
        print(f" >>> {title}")
        print(f"{'='*65}")

    stdin, stdout, stderr = ssh.exec_command(command, get_pty=True)

    # Çıktıyı anlık olarak ekrana akıt
    for line in iter(stdout.readline, ""):
        print(line, end="", flush=True)

    exit_status = stdout.channel.recv_exit_status()
    return exit_status


def update_git_repo(ssh, repo_dir, pm2_app_name, project_title):
    """
    Belirtilen depoyu GitHub'dan günceller (git fetch + reset --hard)
    ve ilgili PM2 servisini yeniden başlatır.
    """
    remote_script = f"""
cat << 'EOF' > /tmp/git_askpass.sh
#!/bin/sh
echo "{GIT_PASSPHRASE}"
EOF
chmod 700 /tmp/git_askpass.sh

export SSH_ASKPASS_REQUIRE=force
export SSH_ASKPASS="/tmp/git_askpass.sh"
export DISPLAY="fake:0"

cd {repo_dir} || exit 1

echo "[*] GitHub üzerinden güncellemeler alınıyor ({repo_dir})..."
git fetch origin main || exit 1

echo "[*] Çalışma dizini origin/main ile senkronize ediliyor..."
git reset --hard origin/main || exit 1

echo "[*] PM2 servisi yeniden başlatılıyor ({pm2_app_name})..."
pm2 restart {pm2_app_name}

echo ""
echo "[*] PM2 Servis Durumu ({pm2_app_name}):"
pm2 status {pm2_app_name}

rm -f /tmp/git_askpass.sh
"""
    exit_code = run_ssh_command(ssh, remote_script, f"{project_title} Güncelleme & PM2 Restart")
    if exit_code == 0:
        print(f"\n[✔] {project_title} BAŞARIYLA GÜNCELLENDİ VE YENİDEN BAŞLATILDI!")
    else:
        print(f"\n[✖] HATA: {project_title} güncellenirken sorun oluştu! (Çıkış Kodu: {exit_code})")
    return exit_code


def option_update_both(ssh):
    """
    1. Hem MonsterDB hem de ValiantShadeWeb projelerini sırayla günceller.
    """
    print("\n" + "=" * 65)
    print("  [1] İKİSİNİ BİRDEN GÜNCELLEME (MonsterDB & ValiantShadeWeb)")
    print("=" * 65)

    code1 = update_git_repo(
        ssh,
        PATHGM_REPO_DIR,
        PM2_APP_MONSTERDB,
        "1/2 - MonsterDB (PATHGM)",
    )
    print("\n" + "-" * 60 + "\n")
    code2 = update_git_repo(
        ssh,
        VALIANT_REPO_DIR,
        PM2_APP_VALIANTSHADE,
        "2/2 - ValiantShadeWeb (Valiant-Shade-Web)",
    )

    print("\n" + "=" * 65)
    if code1 == 0 and code2 == 0:
        print("[✔] HER İKİ PROJE DE BAŞARIYLA GÜNCELLENDİ VE YENİDEN BAŞLATILDI!")
    else:
        print("[!] UYARI: Güncellemeler tamamlandı ancak bazı hatalar oluştu.")
    print("=" * 65)

    run_ssh_command(ssh, "pm2 status", "Tüm PM2 Servislerinin Son Durumu")


def option_update_monsterdb(ssh):
    """
    2. Sadece MonsterDB (PATHGM) projesini günceller.
    """
    update_git_repo(ssh, PATHGM_REPO_DIR, PM2_APP_MONSTERDB, "MonsterDB (PATHGM)")


def option_update_valiant(ssh):
    """
    3. ValiantShadeWeb projesini günceller, cache temizler ve migration çalıştırır.
    """
    update_git_repo(ssh, VALIANT_REPO_DIR, PM2_APP_VALIANTSHADE, "ValiantShadeWeb (Valiant-Shade-Web)")
    cmd = (
        f"cd {VALIANT_REPO_DIR} && "
        "php artisan route:clear && php artisan config:clear && "
        "php artisan migrate:status && php artisan migrate --force"
    )
    exit_code = run_ssh_command(ssh, cmd, "Laravel Cache Temizleme & Migration")
    if exit_code != 0:
        print(f"\n[✖] HATA: Laravel cache temizleme veya migration başarısız oldu (Çıkış Kodu: {exit_code})")


def option_download_data(ssh):
    """
    Sunucudaki 4 ana veritabanı / JSON dosyasını (MonsterDB) yerel bilgisayara indirir.
    """
    print("\n" + "=" * 65)
    print("  SUNUCUDAN YEREL BİLGİSAYARA MONSTERDB VERİLERİNİ İNDİRME")
    print(f"  Hedef Klasör: {DOWNLOAD_DIR}")
    print("=" * 65)

    DOWNLOAD_DIR.mkdir(parents=True, exist_ok=True)

    with ssh.open_sftp() as sftp:
        print(f"\nToplam {len(TARGET_FILES)} dosya indirilecek:\n")
        success_count = 0

        for filename in TARGET_FILES:
            remote_path = f"{PATHGM_DATA_DIR}/{filename}"
            local_path = DOWNLOAD_DIR / filename

            print(f"[+] İndiriliyor: {filename}")
            print(f"    Uzak : {remote_path}")
            print(f"    Yerel: {local_path}")

            try:
                file_attr = sftp.stat(remote_path)
                size_kb = file_attr.st_size / 1024

                sftp.get(remote_path, str(local_path))
                print(f"    [✔] OK ({size_kb:.1f} KB)\n")
                success_count += 1
            except FileNotFoundError:
                print(f"    [!] UYARI: '{filename}' sunucuda bulunamadı, atlanıyor.\n")
            except Exception as err:
                print(f"    [✖] HATA: '{filename}' indirilemedi: {err}\n")

    print("=" * 65)
    print(f"[✔] TAMAMLANDI: {success_count}/{len(TARGET_FILES)} dosya başarıyla indirildi.")
    print(f"    Kayıt Konumu: {DOWNLOAD_DIR}")
    print("=" * 65)


def option_renew_ssl_all(ssh):
    """
    4. Tüm SSL Sertifikalarını (İkisi Birden) yeniler ve Nginx'i yeniden yükler.
    """
    print("\n" + "=" * 65)
    print("  [4] TÜM SSL SERTİFİKALARINI YENİLEME (İkisi Birden)")
    print("=" * 65)

    cmd = (
        "echo '[*] Certbot ile tüm sertifikalar kontrol ediliyor ve yenileniyor...' && "
        "certbot renew --non-interactive --no-random-sleep-on-renew && "
        "echo '[*] Nginx yapılandırması test ediliyor...' && "
        "nginx -t && "
        "echo '[*] Nginx servisi yeniden yükleniyor (systemctl reload nginx)...' && "
        "systemctl reload nginx && "
        "echo '[*] Nginx başarıyla yeniden yüklendi.'"
    )

    exit_code = run_ssh_command(ssh, cmd, "Tüm SSL Sertifikaları Yenileme & Nginx Reload")

    if exit_code == 0:
        print("\n[✔] TÜM SERTİFİKA KONTROLLERİ VE NGINX RELOAD BAŞARIYLA TAMAMLANDI!")
    else:
        print(f"\n[!] BİLGİ: İşlem tamamlandı (Çıkış Kodu: {exit_code}).")


def option_renew_ssl_specific(ssh, cert_name, title):
    """
    Belirli bir sertifikayı yeniler (Normal veya Force Renewal).
    """
    print("\n" + "=" * 65)
    print(f"  {title.upper()} SSL SERTİFİKASI YENİLEME ({cert_name})")
    print("=" * 65)
    print("  [1] Normal Yenileme (Sadece süresi 30 günden az kaldıysa yeniler)")
    print("  [2] Zorla Yenileme (--force-renewal: Süresine bakılmaksızın anında yeniler)")
    print("  [0] İptal")

    sub_choice = input("\nYenileme tipini seçin (1-2) [Varsayılan: 1]: ").strip()
    if sub_choice == "0":
        print("[!] İşlem iptal edildi.")
        return

    force_flag = " --force-renewal" if sub_choice == "2" else ""
    cmd = (
        f"echo '[*] Certbot ile {cert_name} sertifikası yenileniyor{force_flag}...' && "
        f"certbot renew --cert-name {cert_name} --non-interactive{force_flag} && "
        "echo '[*] Nginx yapılandırması test ediliyor...' && "
        "nginx -t && "
        "echo '[*] Nginx servisi yeniden yükleniyor (systemctl reload nginx)...' && "
        "systemctl reload nginx && "
        "echo '[*] Nginx başarıyla yeniden yüklendi.'"
    )

    exit_code = run_ssh_command(ssh, cmd, f"{title} SSL Yenileme & Nginx Reload")

    if exit_code == 0:
        print(f"\n[✔] {title.upper()} SSL YENİLEME VE NGINX RELOAD BAŞARIYLA TAMAMLANDI!")
    else:
        print(f"\n[!] BİLGİ: İşlem tamamlandı (Çıkış Kodu: {exit_code}).")


def option_show_ssl_status(ssh):
    """
    Sertifikaların durumunu, alan adlarını ve kalan gün sürelerini görüntüler.
    """
    print("\n" + "=" * 65)
    print("  SUNUCUDAKİ AKTİF SSL SERTİFİKALARI VE KALAN GÜN BİLGİLERİ")
    print("=" * 65)
    run_ssh_command(ssh, "certbot certificates", "Certbot Sertifika Durumu")


def option_nginx_test_reload(ssh):
    """
    Sadece Nginx yapılandırma testi ve reload işlemi.
    """
    print("\n" + "=" * 65)
    print("  SADECE NGINX TEST & SYSTEMCTL RELOAD")
    print("=" * 65)

    cmd = "nginx -t && systemctl reload nginx"
    exit_code = run_ssh_command(ssh, cmd, "Nginx Test & Reload")

    if exit_code == 0:
        print("\n[✔] NGINX BAŞARIYLA YENİDEN YÜKLENDİ!")
    else:
        print(f"\n[✖] HATA: Nginx reload sırasında hata oluştu (Çıkış Kodu: {exit_code})")


# ==============================================================================
# CANLI SAYFA VERİLERİ ÇEKİCİ  –  [12] numaralı menü seçeneği
# Çekilen veriler: Gazete (gazette_issues + news), NPC (npcs + npc_titles),
#                  Tanrı (god_submissions [approved] + god_domain_overrides)
# Hedef klasör  : VALIANT_DATA_DIR / live_data /
# ==============================================================================

def _psql_json(ssh, sql: str) -> list:
    """Run a PostgreSQL query safely and return its JSON rows."""
    wrapped_sql = f"SELECT COALESCE(json_agg(row_to_json(t)), '[]'::json) FROM ({sql}) t;"
    encoded_sql = base64.b64encode(wrapped_sql.encode("utf-8")).decode("ascii")
    cmd = (
        f"printf '%s' '{encoded_sql}' | base64 -d | "
        f"su postgres -c \"psql -X -v ON_ERROR_STOP=1 -d '{VSW_DB_NAME}' -t -A -f -\""
    )
    _, stdout, stderr = ssh.exec_command(cmd)
    raw = stdout.read().decode("utf-8", errors="replace").strip()
    error = stderr.read().decode("utf-8", errors="replace").strip()
    exit_status = stdout.channel.recv_exit_status()
    if exit_status != 0:
        raise RuntimeError(error or f"PostgreSQL query failed (exit code: {exit_status}).")
    if not raw:
        return []
    try:
        result = json.loads(raw)
    except json.JSONDecodeError as exc:
        raise RuntimeError(f"Could not parse PostgreSQL JSON output: {exc}") from exc
    return result if isinstance(result, list) else []


def _psql_query(ssh, sql: str) -> str:
    """
    SQL sorgusunu doğrudan çalıştırır, raw çıktıyı string döndürür (JSON agg olmadan).
    """
    cmd = f"su postgres -c \"psql -d '{VSW_DB_NAME}' -t -A -c \\\"{sql.replace(chr(34), chr(92)+chr(34))};\\\"\" 2>/dev/null"
    _, stdout, _ = ssh.exec_command(cmd)
    return stdout.read().decode("utf-8", errors="replace").strip()


def _fetch_gazette_data(ssh) -> dict:
    """
    Gazete verilerini çeker:
    - gazette_issues: Tüm sayılar (mevcut sayı önce)
    - news: Her sayıya bağlı haberler (is_active=true, silinmemiş)
    """
    print("\n  [→] Gazete sayıları çekiliyor (gazette_issues)...")

    issues_sql = (
        "SELECT id, issue_number, label, year, month, weekday, day, "
        "published_on::text, is_current, issue_kind, is_locked, "
        "editorial_note, corner_columns, created_at::text, updated_at::text "
        "FROM gazette_issues ORDER BY is_current DESC, issue_number DESC"
    )
    issues = _psql_json(ssh, issues_sql)
    print(f"      Bulunan sayı: {len(issues)}")

    print("  [→] Gazete haberleri çekiliyor (news)...")
    news_sql = (
        "SELECT id, title, category, badge_color, tag, date_text, "
        "description, full_story, testimony, author, author_role, "
        "news_type, status, image_url, button_text, button_url, "
        "button_color, location_badge, stats, \"order\", is_active, "
        "created_at::text, updated_at::text "
        "FROM news WHERE deleted_at IS NULL ORDER BY \"order\" ASC, id DESC"
    )
    news = _psql_json(ssh, news_sql)
    print(f"      Bulunan haber: {len(news)}")

    return {"gazette_issues": issues, "news": news}


def _fetch_npc_data(ssh) -> dict:
    """
    NPC verilerini çeker:
    - npcs: Tüm NPC'ler (durum, unvan ilişkisi dahil)
    - npc_titles: Tüm unvanlar
    - Pivot: npc_npc_title (hangi NPC'nin hangi unvanı var)
    """
    print("\n  [→] NPC kayıtları çekiliyor (npcs)...")
    npcs_sql = (
        "SELECT n.id, n.corrects_npc_id, "
        "concat_ws(' ', n.first_name, n.mid_name, n.last_name) AS name, "
        "n.first_name, n.mid_name, n.last_name, n.profession, n.race, "
        "n.faction, n.location, n.status, n.approval_status, n.image_path, "
        "n.summary, n.background, n.notes, n.search_name, n.search_content, "
        "n.created_at::text, n.updated_at::text "
        "FROM npcs n WHERE n.approval_status = 'approved' "
        "ORDER BY n.first_name ASC, n.last_name ASC, n.id ASC"
    )
    npcs = _psql_json(ssh, npcs_sql)
    print(f"      Bulunan NPC: {len(npcs)}")

    print("  [→] NPC unvanları çekiliyor (npc_titles)...")
    titles_sql = "SELECT id, name, search_name FROM npc_titles ORDER BY name ASC"
    titles = _psql_json(ssh, titles_sql)
    print(f"      Bulunan unvan: {len(titles)}")

    print("  [→] NPC-Unvan ilişkileri çekiliyor (npc_npc_title)...")
    pivot_sql = "SELECT npc_id, npc_title_id FROM npc_npc_title ORDER BY npc_id"
    pivot = _psql_json(ssh, pivot_sql)
    print(f"      Bulunan ilişki: {len(pivot)}")

    return {"npcs": npcs, "npc_titles": titles, "npc_title_assignments": pivot}


def _fetch_god_data(ssh) -> dict:
    """
    Tanrı verilerini çeker:
    - god_submissions: Onaylanmış tanrı kayıtları (approval_status = 'approved')
    - god_domain_overrides: Domain/alan geçersizleştirmeleri (canlı canonical veri)
    """
    print("\n  [→] Tanrı kayıtları çekiliyor (god_submissions - approved)...")
    gods_sql = (
        "SELECT id, slug, corrects_slug, approval_status, name, epithet, "
        "alignment, category, domains, subdomains, weapon, summary, "
        "profile_text, profile_image, search_content, "
        "created_at::text, updated_at::text "
        "FROM god_submissions WHERE approval_status = 'approved' ORDER BY name ASC"
    )
    gods = _psql_json(ssh, gods_sql)
    print(f"      Onaylı tanrı: {len(gods)}")

    print("  [→] Tanrı domain geçersizleştirmeleri çekiliyor (god_domain_overrides)...")
    overrides_sql = (
        "SELECT slug, name, epithet, alignment, category, domains, subdomains, "
        "weapon, summary, profile_text, profile_image, "
        "created_at::text, updated_at::text "
        "FROM god_domain_overrides ORDER BY name ASC"
    )
    overrides = _psql_json(ssh, overrides_sql)
    print(f"      Domain override: {len(overrides)}")

    return {"gods_approved": gods, "god_domain_overrides": overrides}


def option_fetch_live_page_data(ssh):
    """
    [12] Canlı Sayfa Verileri Çek:
    Sunucudaki PostgreSQL veritabanından Gazete, NPC ve Tanrı
    sayfalarına ait verileri JSON olarak yerel proje klasörüne indirir.
    """
    print("\n" + "=" * 70)
    print("  [12] CANLI SAYFA VERİLERİ ÇEK (GAZETe / NPC / TANRI)")
    print(f"       Hedef: {VALIANT_DATA_DIR / 'live_data'}")
    print("=" * 70)

    # Alt menü
    print("\n  Hangi verileri çekmek istersiniz?")
    print("  [1] Gazete (gazette_issues + news)")
    print("  [2] NPC (npcs + npc_titles + ilişkiler)")
    print("  [3] Tanrı (god_submissions [approved] + god_domain_overrides)")
    print("  [4] Hepsi (Gazete + NPC + Tanrı)")
    print("  [0] İptal")
    sub = input("\n  Seçiminiz (0-4): ").strip()

    if sub == "0":
        print("[!] İşlem iptal edildi.")
        return

    # Hedef klasörü hazırla
    out_dir = VALIANT_DATA_DIR / "live_data"
    out_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.datetime.now().strftime("%Y%m%d_%H%M%S")

    fetch_map = {
        "1": [("gazete", _fetch_gazette_data)],
        "2": [("npc",    _fetch_npc_data)],
        "3": [("tanri",  _fetch_god_data)],
        "4": [
            ("gazete", _fetch_gazette_data),
            ("npc",    _fetch_npc_data),
            ("tanri",  _fetch_god_data),
        ],
    }

    if sub not in fetch_map:
        print("[!] Geçersiz seçim.")
        return

    saved_files = []

    for key, fn in fetch_map[sub]:
        print(f"\n{'─'*65}")
        print(f"  ▶ {key.upper()} verileri çekiliyor...")
        print(f"{'─'*65}")

        try:
            data = fn(ssh)
            if not data:
                print(f"  [!] {key.upper()} için veri döndürülmedi, atlanıyor.")
                continue

            # Her veri türü için ayrı JSON dosyası kaydet
            filename = f"{key}_{timestamp}.json"
            filepath = out_dir / filename
            payload = {
                "source": "valiantshade.com (PostgreSQL)",
                "fetched_at": timestamp,
                "category": key,
                "data": data,
            }
            filepath.write_text(
                json.dumps(payload, ensure_ascii=False, indent=2),
                encoding="utf-8",
            )
            size_kb = filepath.stat().st_size / 1024
            print(f"\n  [✔] {filename} kaydedildi ({size_kb:.1f} KB)")
            saved_files.append(str(filepath))

        except Exception as err:
            print(f"\n  [✖] {key.upper()} verisi çekilirken hata: {err}")

    print("\n" + "=" * 70)
    if saved_files:
        print(f"[✔] TAMAMLANDI: {len(saved_files)} dosya başarıyla kaydedildi.")
        for f in saved_files:
            print(f"    → {f}")
    else:
        print("[!] Hiçbir dosya kaydedilemedi.")
    print("=" * 70)


def option_pm2_status_logs(ssh):
    """
    PM2 servislerinin durumunu ve seçilen uygulamanın loglarını ekrana getirir.
    """
    print("\n" + "=" * 65)
    print("  PM2 SERVİS DURUMU VE CANLI LOGLAR")
    print("=" * 65)

    run_ssh_command(ssh, "pm2 status", "Mevcut PM2 Servisleri")

    print("\nHangi uygulamanın son loglarını görmek istersiniz?")
    print(f"  [1] {PM2_APP_MONSTERDB} (PATHGM)")
    print(f"  [2] {PM2_APP_VALIANTSHADE} (Valiant-Shade-Web)")
    print("  [3] Her İkisi")
    print("  [0] Ana menüye dön")
    sub_choice = input("\nSeçiminiz (0-3): ").strip()

    if sub_choice == "1":
        cmd = f"echo '--- {PM2_APP_MONSTERDB} SON 30 SATIR LOG ---' && pm2 logs {PM2_APP_MONSTERDB} --lines 30 --nostream"
        run_ssh_command(ssh, cmd, f"{PM2_APP_MONSTERDB} Logları")
    elif sub_choice == "2":
        cmd = f"echo '--- {PM2_APP_VALIANTSHADE} SON 30 SATIR LOG ---' && pm2 logs {PM2_APP_VALIANTSHADE} --lines 30 --nostream"
        run_ssh_command(ssh, cmd, f"{PM2_APP_VALIANTSHADE} Logları")
    elif sub_choice == "3":
        cmd = (
            f"echo '--- {PM2_APP_MONSTERDB} SON 20 SATIR LOG ---' && pm2 logs {PM2_APP_MONSTERDB} --lines 20 --nostream && "
            f"echo '' && echo '--- {PM2_APP_VALIANTSHADE} SON 20 SATIR LOG ---' && pm2 logs {PM2_APP_VALIANTSHADE} --lines 20 --nostream"
        )
        run_ssh_command(ssh, cmd, "Tüm Servislerin Logları")


def print_menu():
    """Terminal ana menüsünü ekrana basar."""
    print("\n" + "=" * 70)
    print("      VALIANT SHADE & MONSTERDB - SUNUCU YÖNETİM PANELİ")
    print(f"      Sunucu: {HOST} | Kullanıcı: {USERNAME}")
    print("=" * 70)
    print("  -- GÜNCELLEME İŞLEMLERİ (GIT FETCH + RESET + PM2 RESTART) --")
    print("  [1]  İkisini Birden Güncelle (MonsterDB & ValiantShadeWeb)")
    print("  [2]  Sadece MonsterDB Güncelle (/var/www/PATHGM)")
    print("  [3]  ValiantShadeWeb Güncelle + Cache Temizle + Migration")
    print("")
    print("  -- SSL SERTİFİKA İŞLEMLERİ (CERTBOT & NGINX RELOAD) --")
    print("  [4]  SSL Sertifikalarını Yenile (İkisi Birden)")
    print(f"  [5]  Sadece ValiantShade SSL Yenile ({SSL_CERT_VALIANTSHADE})")
    print(f"  [6]  Sadece MonsterDB / IP SSL Yenile ({SSL_CERT_MONSTERDB})")
    print("  [7]  SSL Sertifika Durumlarını İncele (Kalan Gün Sayıları)")
    print("")
    print("  -- VERİ YEDEKLEME & İNDİRME --")
    print("  [8]  MonsterDB Verilerini Bilgisayara İndir (4 JSON Dosyası)")
    print(f"       (Hedef: {DOWNLOAD_DIR})")
    print("")
    print("  -- SERVİS DURUMU & NGINX --")
    print("  [9]  PM2 Durumu ve Canlı Logları İncele")
    print("  [10] Sadece Nginx Yapılandırmasını Test Et & Yeniden Yükle")
    print("")
    print("  -- KOMBİNE İŞLEM --")
    print("  [11] Hepsi Bir Arada: İkisini de Güncelle [1] + MonsterDB Verilerini İndir [8]")
    print("")
    print("  -- CANLI SAYFA VERİLERİ (ValiantShade Web - PostgreSQL) --")
    print("  [12] Gazete / NPC / Tanrı Sayfası Verilerini Çek & Kaydet")
    print(f"       (Hedef: {VALIANT_DATA_DIR / 'live_data'})")
    print("")
    print("  [0]  Çıkış")
    print("=" * 70)


def main():
    ssh = None
    try:
        ssh = create_ssh_client()
    except paramiko.AuthenticationException:
        print("\n[✖] HATA: SSH kullanıcı adı veya şifre hatalı.")
        sys.exit(1)
    except Exception as exc:
        print(f"\n[✖] HATA: Sunucuya bağlanırken sorun oluştu: {exc}")
        sys.exit(1)

    while True:
        try:
            print_menu()
            choice = input("\nLütfen yapmak istediğiniz işlemi seçin (0-12): ").strip()

            if choice == "1":
                option_update_both(ssh)
            elif choice == "2":
                option_update_monsterdb(ssh)
            elif choice == "3":
                option_update_valiant(ssh)
            elif choice == "4":
                option_renew_ssl_all(ssh)
            elif choice == "5":
                option_renew_ssl_specific(ssh, SSL_CERT_VALIANTSHADE, "ValiantShade.com")
            elif choice == "6":
                option_renew_ssl_specific(ssh, SSL_CERT_MONSTERDB, "MonsterDB (158.51.78.172)")
            elif choice == "7":
                option_show_ssl_status(ssh)
            elif choice == "8":
                option_download_data(ssh)
            elif choice == "9":
                option_pm2_status_logs(ssh)
            elif choice == "10":
                option_nginx_test_reload(ssh)
            elif choice == "11":
                option_update_both(ssh)
                option_download_data(ssh)
            elif choice == "12":
                option_fetch_live_page_data(ssh)
            elif choice in ("0", "q", "exit"):
                print("\nProgramdan çıkılıyor. İyi çalışmalar!")
                break
            else:
                print("\n[!] Geçersiz seçim yaptınız. Lütfen menüdeki seçeneklerden birini girin.")

            input("\nDevam etmek için [ENTER] tuşuna basın...")

        except KeyboardInterrupt:
            print("\n\nİşlem kullanıcı tarafından iptal edildi. Çıkılıyor...")
            break
        except Exception as err:
            print(f"\n[✖] Beklenmeyen bir hata oluştu: {err}")
            try:
                print("\n[*] Bağlantı tazeleniyor...")
                ssh.close()
                ssh = create_ssh_client()
            except Exception as re_err:
                print(f"[✖] Yeniden bağlanılamadı: {re_err}")
                break

    if ssh:
        try:
            ssh.close()
        except Exception:
            pass


if __name__ == "__main__":
    main()
