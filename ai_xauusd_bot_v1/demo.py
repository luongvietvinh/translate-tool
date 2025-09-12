import asyncio
import aiohttp
from bs4 import BeautifulSoup
import pandas as pd
from datetime import datetime

# Cấu hình
EXCHANGE_RATE = 1360  # Tỷ giá KRW/USD (có thể thay đổi theo thực tế)
THRESHOLD_PERCENT = 1.5
AMOUNT_USD = 1000
LOG_FILE = "ngnos_arbitrage_log.csv"

# Khởi tạo file log
try:
    pd.read_csv(LOG_FILE)
except FileNotFoundError:
    df = pd.DataFrame(columns=["timestamp", "okx_price", "ngnos_price_krw", "ngnos_price_usd", "spread_percent", "profit_usd"])
    df.to_csv(LOG_FILE, index=False)

# Lấy giá từ OKX
async def get_okx_price(session):
    url = "https://www.okx.com/api/v5/market/ticker?instId=SOL-USDT"
    try:
        async with session.get(url) as resp:
            data = await resp.json()
            return float(data["data"][0]["last"])
    except Exception as e:
        print("❌ Lỗi lấy giá từ OKX:", e)
        return None

# Lấy giá từ NGNOS.com (web scraping)
async def get_ngnos_price(session):
    url = "https://ngnos.com/"
    try:
        async with session.get(url) as resp:
            html = await resp.text()
            soup = BeautifulSoup(html, "lxml")
            table = soup.find("table", {"class": "table"})
            rows = table.find_all("tr")

            for row in rows:
                cols = row.find_all("td")
                if len(cols) > 0 and "SOL" in cols[0].text:
                    krw_text = cols[1].text.strip().replace(",", "").replace("₩", "")
                    return float(krw_text)
        print("⚠️ Không tìm thấy giá SOL trên NGNOS.")
        return None
    except Exception as e:
        print("❌ Lỗi lấy giá từ NGNOS:", e)
        return None

# Kiểm tra arbitrage
async def check_arbitrage():
    async with aiohttp.ClientSession() as session:
        okx_price = await get_okx_price(session)
        ngnos_price_krw = await get_ngnos_price(session)

        if okx_price is None or ngnos_price_krw is None:
            print("⚠️ Không đủ dữ liệu.")
            return

        ngnos_price_usd = ngnos_price_krw / EXCHANGE_RATE
        spread = ((ngnos_price_usd - okx_price) / okx_price) * 100
        profit = (ngnos_price_usd - okx_price) * (AMOUNT_USD / okx_price)

        print(f"\n⏱️ {datetime.now().strftime('%H:%M:%S')}")
        print(f"  OKX   : ${okx_price:.2f}")
        print(f"  NGNOS : ₩{ngnos_price_krw:,.0f} ≈ ${ngnos_price_usd:.2f}")
        print(f"  Spread: {spread:.2f}%")

        if spread >= THRESHOLD_PERCENT:
            print(f"🚨 Cơ hội Arbitrage! Lợi nhuận giả lập: ${profit:.2f}")
            # Ghi vào CSV
            df = pd.read_csv(LOG_FILE)
            df.loc[len(df)] = {
                "timestamp": datetime.now().isoformat(),
                "okx_price": okx_price,
                "ngnos_price_krw": ngnos_price_krw,
                "ngnos_price_usd": ngnos_price_usd,
                "spread_percent": spread,
                "profit_usd": profit
            }
            df.to_csv(LOG_FILE, index=False)
        else:
            print("📉 Spread chưa đủ lớn để giao dịch.")

# Vòng lặp
async def main_loop():
    while True:
        try:
            await check_arbitrage()
            await asyncio.sleep(15)
        except KeyboardInterrupt:
            print("⛔ Dừng bot.")
            break
        except Exception as e:
            print("❌ Lỗi hệ thống:", e)
            await asyncio.sleep(5)

if __name__ == "__main__":
    asyncio.run(main_loop())
