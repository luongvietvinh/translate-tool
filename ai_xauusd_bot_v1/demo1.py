import asyncio
import aiohttp
from datetime import datetime
import pandas as pd

# ========= Cấu hình =========
AMOUNT_USD = 1000                # Số tiền giả lập giao dịch
THRESHOLD_PERCENT = 1.5          # Ngưỡng chênh lệch để báo cơ hội (%)
EXCHANGE_RATE_KRW_PER_USD = 1360 # Tỷ giá USD/KRW
LOG_FILE = "kr_arbitrage_log.csv"
SLEEP_SECONDS = 10

# ========= Khởi tạo log file nếu chưa có =========
try:
    pd.read_csv(LOG_FILE)
except FileNotFoundError:
    df = pd.DataFrame(columns=["timestamp", "okx_price", "upbit_price_krw", "upbit_price_usd", "spread_percent", "profit_usd"])
    df.to_csv(LOG_FILE, index=False)

# ========= Hàm lấy giá =========
async def get_price(session, name, url, path):
    try:
        async with session.get(url, timeout=5) as resp:
            data = await resp.json()
            for p in path:
                data = data[p]
            return name, float(data)
    except Exception as e:
        print(f"❌ Lỗi khi lấy giá từ {name}: {e}")
        return name, None

# ========= Logic chính =========
async def check_arbitrage():
    async with aiohttp.ClientSession() as session:
        urls = [
            ("OKX", "https://www.okx.com/api/v5/market/ticker?instId=SOL-USDT", ["data", 0, "last"]),
            ("Upbit", "https://api.upbit.com/v1/ticker?markets=KRW-SOL", [0, "trade_price"]),
        ]

        tasks = [get_price(session, name, url, path) for name, url, path in urls]
        results = await asyncio.gather(*tasks)

        prices = {name: price for name, price in results if price is not None}

        if "OKX" not in prices or "Upbit" not in prices:
            print("⚠️ Không đủ dữ liệu.")
            return

        okx_price_usd = prices["OKX"]
        upbit_price_krw = prices["Upbit"]
        upbit_price_usd = upbit_price_krw / EXCHANGE_RATE_KRW_PER_USD
        spread_percent = ((upbit_price_usd - okx_price_usd) / okx_price_usd) * 100
        profit = (upbit_price_usd - okx_price_usd) * (AMOUNT_USD / okx_price_usd)

        print(f"\n⏱️ {datetime.now().strftime('%H:%M:%S')}- Giá SOL:")
        print(f"  OKX   : ${okx_price_usd:.2f}")
        print(f"  Upbit : ₩{upbit_price_krw:,.0f} ≈ ${upbit_price_usd:.2f} (USD)")
        print(f"  Spread: {spread_percent:.2f}%")

        if spread_percent >= THRESHOLD_PERCENT:
            print(f"🚨 Cơ hội Arbitrage! Lợi nhuận giả lập: ${profit:.2f} trên {AMOUNT_USD}$ đầu tư")

            # Ghi log
            new_row = {
                "timestamp": datetime.now().isoformat(),
                "okx_price": okx_price_usd,
                "upbit_price_krw": upbit_price_krw,
                "upbit_price_usd": upbit_price_usd,
                "spread_percent": spread_percent,
                "profit_usd": profit
            }
            df = pd.read_csv(LOG_FILE)
            df.loc[len(df)] = new_row
            df.to_csv(LOG_FILE, index=False)
        else:
            print("📉 Spread chưa đủ lớn để thực hiện giao dịch.")

# ========= Lặp liên tục =========
async def main_loop():
    while True:
        try:
            await check_arbitrage()
            await asyncio.sleep(SLEEP_SECONDS)
        except KeyboardInterrupt:
            print("⛔ Dừng bot.")
            break
        except Exception as e:
            print(f"❌ Lỗi hệ thống: {e}")
            await asyncio.sleep(5)

if __name__ == "__main__":
    asyncio.run(main_loop())
