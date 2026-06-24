import asyncio
import os
import time
import pandas as pd
from playwright.async_api import async_playwright

DOWNLOAD_DIR = "downloads"
FINAL_OUTPUT = os.path.join(DOWNLOAD_DIR, "market_insight_all.xlsx")
os.makedirs(DOWNLOAD_DIR, exist_ok=True)

# ============================
# 🎯 PARAMETER FILTER
# ============================
FILTERS = {
    "bulan": "Desember 2025",
    "provinsi": "Jakarta D.K.I.",
    "models": ["ayla", "gran max", "luxio", "rocky", "sigra", "sirion", "terios", "accord", "br-v", "city", "civic", "cr-v", "hr-v", "jazz", "mobilio", "wr-v", "creta", "palisade", "santa fe", "stargazer", "staria", "cx-3", "cx-30", "cx-5", "xforce", "xpander", "apv", "baleno", "ertiga", "grand vitara", "ignis", "jimny", "karimun", "s-presso", "xl7", "agya", "alphard", "avanza", "calya", "camry", "fortuner", "kijang innova", "land cruiser", "raize", "rush", "sienta", "vellfire", "veloz", "vios", "yaris"],  # daftar model yang mau di-loop
    "transmisi": "Pilih Semua",
    "tahun_awal": 2019,
    "tahun_akhir": 2025
}

# "ayla", "gran max", "luxio", "rocky", "sigra", "sirion", "terios", "xenia", "accord", "brio", "br-v", "city", "civic", "cr-v", "freed", "hr-v", "jazz", "mobilio", "odyssey", "wr-v", "creta", "palisade", "santa fe", "stargazer", "staria", "tucson", "venue", "cx-3", "cx-30", "cx-5", "cx-60", "cx-8", "cx-80", "cx-9", "2", "3", "6", "outlander", "pajero", "strada", "xforce", "xpander", "grand livina", "juke", "livina", "serena", "terra", "xtrail", "apv", "baleno", "ertiga", "fronx", "grand vitara", "ignis", "jimny", "karimun", "s-presso", "xl7", "agya", "alphard", "avanza", "calya", "camry", "chr", "fortuner", "kijang innova", "land cruiser", "raize", "rush", "sienta", "vellfire", "veloz", "vios", "voxy", "yaris"

# ============================
# 🔧 FUNGSI SET FILTER
# ============================
async def apply_filters(page, bulan, provinsi, model, transmisi, tahun_awal, tahun_akhir, first_time):
    """Set filter di halaman sesuai parameter"""
    # Klik tombol Filter hanya pertama kali
    if first_time:
        await page.click("button:has-text('Filter')")
        await page.wait_for_timeout(800)

    # === Bulan ===
    await page.click("text=Bulan")
    await page.wait_for_timeout(500)
    await page.click(f"label:has-text('{bulan}')")

    # === Provinsi / Kota ===
    await page.click("text=Provinsi / Kota")
    await page.wait_for_timeout(500)
    await page.click(f"label:has-text('{provinsi}')")

    # === Merek & Model ===
    await page.click("text=Merek & Model")
    await page.fill("input[placeholder='Search']", model)
    await page.wait_for_timeout(1000)

    # cek apakah model tersedia di daftar
    model_locator = page.locator(f"label:has-text('{model}')")
    model_count = await model_locator.count()

    if model_count == 0:
        print(f"⏭️ Model '{model}' tidak ditemukan, lewati model ini...")
        return False

    # klik model jika ditemukan
    # await page.click(f"label:has-text('{model}')")
    await model_locator.first.click()

    # === Transmisi ===
    await page.click("text=Transmisi")
    if await page.locator(f"text={transmisi}").count() > 0:
        await page.click(f"text={transmisi}")

    await page.click("text=Tahun")
    tahun_tersedia = False  # flag untuk melacak apakah ada tahun yang tersedia

    for tahun in range(int(tahun_awal), int(tahun_akhir) + 1):
        selector = f"label:has-text('{tahun}')"
        count = await page.locator(selector).count()

        if count > 0:
            tahun_tersedia = True
            await page.click(selector)
        else:
            print(f"⚠️ Tahun {tahun} tidak tersedia, lewati tahun ini...")

    if not tahun_tersedia:
        print("⏭️ Tidak ada pilihan tahun dari 2019-2025, lewati model ini...")
        return False  # keluar dari fungsi, tapi kasih tanda bahwa model dilewati

    # === Terapkan ===
    await page.click("button:has-text('Terapkan')")
    print(f"✅ Filter '{model}' diterapkan, menunggu data dimuat...")

    # tunggu sampai tombol Download aktif → indikasi data sudah keload
    await page.wait_for_selector("button:has-text('Download')", state="visible", timeout=60000)
    await page.wait_for_timeout(1000)

    return True  # menandakan filter berhasil diterapkan

# ============================
# 💾 FUNGSI DOWNLOAD FILE
# ============================
async def download_excel(page, bulan, provinsi, model):
    """Klik download dan pilih format Excel"""
    try:
        # pastikan tombol Download benar-benar terlihat dan aktif
        await page.wait_for_selector("button:has-text('Download')", state="visible", timeout=30000)
        await page.wait_for_timeout(1000)

        async with page.expect_download(timeout=60000) as download_info:  # kasih waktu 60 detik
            await page.click("button:has-text('Download')")
            # tunggu menu Excel muncul
            await page.wait_for_selector("text=Excel", timeout=3000)
            await page.click("text=Excel")

        download = await download_info.value
        filename = f"market_insight_{bulan}_{provinsi}_{model}.xlsx".replace(" ", "_")
        save_path = os.path.join(DOWNLOAD_DIR, filename)
        await download.save_as(save_path)

        print(f"📁 File tersimpan: {filename}")
        return save_path

    except Exception as e:
        print(f"❌ Gagal download untuk model '{model}': {e}")
        return None

# ============================
# 🚀 MAIN AUTOMATION
# ============================
async def run(playwright):
    browser = await playwright.chromium.launch(headless=False)
    context = await browser.new_context(accept_downloads=True)
    page = await context.new_page()

    # === LOGIN ===
    await page.goto("https://dashboard.olx.co.id/bca-finance")
    await page.wait_for_selector("input[placeholder='812345678910']")
    phone_number = "89601323047" # 89601323047
    await page.fill("input[placeholder='812345678910']", phone_number)
    await page.click("button:has-text('Masuk')")

    input("🔐 Masukkan OTP secara manual, lalu tekan ENTER setelah login selesai > ")

    await page.wait_for_url("**/landing-page", timeout=15000)
    await page.goto("https://dashboard.olx.co.id/bca-finance/market-insight")
    await page.wait_for_selector("div", timeout=1000)

    downloaded_files = []
    first_time = True

    # === LOOP untuk setiap model ===
    for model in FILTERS["models"]:
        print(f"\n🚗 Proses model: {model}")

        success = await apply_filters(
            page,
            FILTERS["bulan"],
            FILTERS["provinsi"],
            model,
            FILTERS["transmisi"],
            FILTERS["tahun_awal"],
            FILTERS["tahun_akhir"],
            first_time
        )

        if success:
            try:
                # coba tunggu elemen muncul (maks 10 detik)
                no_data_locator = await page.wait_for_selector(
                    "p.text-center.mt-1.opacity-40.text-gray-700", timeout=10000
                )
                text_content = await no_data_locator.text_content()

                if "Tidak ada data yang sesuai dengan filter yang diterapkan" in text_content:
                    print(f"⚠️ Model {model}: Tidak ada data yang sesuai, skip download.")
                    skip_model = True
                else:
                    skip_model = False

            except Exception:
                # kalau elemen tidak muncul (TimeoutError), berarti datanya ADA
                skip_model = False

            # kalau ada data → lanjut download
            if not skip_model:
                save_path = await download_excel(page, FILTERS["bulan"], FILTERS["provinsi"], model)
                if save_path:
                    downloaded_files.append(save_path)

            first_time = False # setelah model pertama, ubah flag agar tidak klik tombol filter lagi
            await page.click("button:has-text('Filter')") # buka modal filter lagi

        else:
            print(f"⏭️ Lewati download untuk model {model} karena tidak ada data (filter gagal).")

        # 🧹 klik "Hapus Semua" untuk reset filter
        try:
            await page.wait_for_selector(
                "button.border-bluePrimary.text-bluePrimary:has-text('Hapus Semua')", timeout=3000
            )
            await page.locator("button.border-bluePrimary.text-bluePrimary:has-text('Hapus Semua')").click()
            print("🧹 Filter dihapus, siap lanjut ke model berikutnya.")
        except Exception:
            print("❌ Tombol 'Hapus Semua' tidak muncul, lanjut ke filter berikutnya.")
        await page.wait_for_timeout(800)

    # === gabungkan semua hasil ===
    print("\n📊 Menggabungkan semua file Excel...")
    dfs = []
    for f in downloaded_files:
        try:
            df = pd.read_excel(f)
            parts = os.path.basename(f).replace(".xlsx", "").split("_")
            df["Bulan"] = parts[2]
            df["Provinsi"] = parts[3]
            df["Model"] = parts[4]
            dfs.append(df)
        except Exception as e:
            print(f"⚠️ Gagal baca {f}: {e}")

    if dfs:
        final_df = pd.concat(dfs, ignore_index=True)
        final_df.to_excel(FINAL_OUTPUT, index=False)
        print(f"\n🎉 Semua data tergabung di: {FINAL_OUTPUT}")
    else:
        print("❌ Tidak ada file Excel yang terbaca.")

    input("\n🕵️ Tekan ENTER jika sudah selesai melihat browser > ")

    await context.close()
    await browser.close()

# ============================
# 🏁 RUN SCRIPT
# ============================
async def main():
    async with async_playwright() as playwright:
        await run(playwright)

if __name__ == "__main__":
    asyncio.run(main())