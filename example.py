"""
twint - Legacy X (Twitter) Scraper Example & Excel Exporter
This script demonstrates how to programmatically use twint to search tweets and profiles.

Known Issue (June 2026):
twint is completely dead. It has not been maintained since 2021. It relies on the retired
X legacy endpoints and lacks support for modern X cookie-based authentication. Additionally,
its dependencies (such as asyncio and aiohttp-socks) are incompatible with modern Python 3.10+ environments.
"""
from __future__ import annotations

import sys
from pathlib import Path
from typing import Any

import openpyxl
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


def create_excel_report(
    file_path: str | Path,
    tweets: list[Any],
    user_tweets: list[Any],
    error_message: str | None = None
) -> None:
    """
    Exports collected twint data to a single Excel file with multiple sheets.
    If an error occurs (or 0 results are returned), writes a status report.
    """
    wb = openpyxl.Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)

    # Styles
    header_font = Font(name="Calibri", size=11, bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F497D", end_color="1F497D", fill_type="solid")
    title_font = Font(name="Calibri", size=14, bold=True, color="1F497D")
    data_font = Font(name="Calibri", size=11)

    # ------------------------------------------------------------------
    # Sheet 1: Sistem Durumu
    # ------------------------------------------------------------------
    ws_profile = wb.create_sheet(title="Sistem Durumu")
    ws_profile.append(["X Profil Analiz Raporu (twint)"])
    ws_profile.cell(row=1, column=1).font = title_font
    ws_profile.append([])

    if error_message:
        ws_profile.append(["❌ HATA RAPORU"])
        ws_profile.append([error_message])
        ws_profile.cell(row=3, column=1).font = Font(name="Calibri", size=12, bold=True, color="FF0000")
    else:
        ws_profile.append(["Durum", "Detay"])
        ws_profile.append(["Çalışma Durumu", "Kütüphane Ölü (X Güncellemeleri ve Python Uyumsuzluğu)"])

    # ------------------------------------------------------------------
    # Sheet 2: Tweet Arama Sonuçları
    # ------------------------------------------------------------------
    ws_search = wb.create_sheet(title="Tweet Arama Sonuçları")
    ws_search.append(["Tweet ID", "Yazar", "Tarih", "Tweet İçeriği", "Beğeni S.", "Retweet S.", "Bağlantı"])
    for col_idx in range(1, 8):
        cell = ws_search.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for t in tweets:
        ws_search.append([
            str(getattr(t, "id", "")),
            f"@{getattr(t, 'username', '')}",
            str(getattr(t, "datestamp", getattr(t, "datetime", ""))),
            getattr(t, "tweet", ""),
            getattr(t, "likes_count", 0),
            getattr(t, "retweets_count", 0),
            getattr(t, "link", "")
        ])

    # ------------------------------------------------------------------
    # Sheet 3: Zaman Tüneli Tweetleri
    # ------------------------------------------------------------------
    ws_tweets = wb.create_sheet(title="Zaman Tüneli Tweetleri")
    ws_tweets.append(["Tweet ID", "Tarih", "Tweet İçeriği", "Beğeni S.", "Retweet S.", "Bağlantı"])
    for col_idx in range(1, 7):
        cell = ws_tweets.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill

    for t in user_tweets:
        ws_tweets.append([
            str(getattr(t, "id", "")),
            str(getattr(t, "datestamp", getattr(t, "datetime", ""))),
            getattr(t, "tweet", ""),
            getattr(t, "likes_count", 0),
            getattr(t, "retweets_count", 0),
            getattr(t, "link", "")
        ])

    # Column width optimization
    for ws in wb.worksheets:
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                cell.font = data_font
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(max(max_len + 3, 10), 60)

    # Save to disk
    file_path = Path(file_path)
    file_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(file_path)
    wb.close()
    print(f"\n[+] Excel raporu kaydedildi: {file_path}")


def scrape_data():
    """
    Orchestrates the scraping with twint.
    """
    print("\n" + "="*50)
    print("🔑 TWINT INITIALIZATION")
    print("="*50)

    tweets_list = []
    user_tweets_list = []
    error_msg = None

    import importlib.util
    if importlib.util.find_spec("twint") is None:
        error_msg = "Hata: 'twint' kütüphanesi yüklü değil."
        print(f"[-] {error_msg}")
    else:
        target_user = "XDevelopers"
        query = "ChatGPT lang:tr"

        try:
            print("[*] Dynamically importing twint modules...")
            import twint
            
            # Configure search
            print(f"[*] '{query}' araması yapılandırılıyor...")
            c = twint.Config()
            c.Search = query
            c.Limit = 10
            c.Store_object = True
            c.Store_object_tweets_list = tweets_list

            # 1. Run Search
            print("[*] Arama çalıştırılıyor...")
            twint.run.Search(c)
            print(f"  - {len(tweets_list)} tweet bulundu.")

            # Configure profile timeline
            print(f"\n[*] @{target_user} zaman tüneli yapılandırılıyor...")
            c_user = twint.Config()
            c_user.Username = target_user
            c_user.Limit = 10
            c_user.Store_object = True
            c_user.Store_object_tweets_list = user_tweets_list

            # 2. Run Profile
            print("[*] Zaman tüneli çekimi çalıştırılıyor...")
            twint.run.Profile(c_user)
            print(f"  - {len(user_tweets_list)} tweet çekildi.")

            if len(tweets_list) == 0 and len(user_tweets_list) == 0:
                error_msg = "twint 0 sonuç döndürdü. Girişsiz misafir istekleri engellendiğinden kütüphane artık çalışmamaktadır."

        except Exception as e:
            error_msg = f"Hata Sınıfı: {e.__class__.__name__} | Detay: {str(e)}"
            print(f"\n[-] TWINT ÇALIŞMA ZAMANI HATASI: {error_msg}")
            print("[!] Not: twint modern Python sürümleri ve X engelleri ile uyumsuzdur.")

    # Save to Excel
    create_excel_report(
        file_path="twint/twint_results.xlsx",
        tweets=tweets_list,
        user_tweets=user_tweets_list,
        error_message=error_msg
    )


if __name__ == "__main__":
    scrape_data()
