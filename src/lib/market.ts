export type AssetId = "btc" | "eth" | "xau" | "eurusd" | "gbpusd";
export type MarketId = "crypto" | "metals" | "forex";

export interface AssetDef {
  id: AssetId;
  name: string;
  symbol: string;
  market: MarketId;
  unit: string;
  decimals: number;
  seed: number;
  vol: number;
  desc: string;
  sourceName: string;
  sourceUrl: string;
}

export const MARKET_META: Record<MarketId, { label: string; color: string }> = {
  crypto: { label: "کریپتوکارنسی", color: "#e8b64c" },
  metals: { label: "فلزات گرانبها", color: "#9fb3d9" },
  forex: { label: "فارکس", color: "#56c8b4" },
};

export const ASSETS: AssetDef[] = [
  {
    id: "btc",
    name: "بیت‌کوین",
    symbol: "BTC / USD",
    market: "crypto",
    unit: "دلار",
    decimals: 0,
    seed: 97418,
    vol: 0.0032,
    desc: "نخستین و بزرگ‌ترین رمزارز جهان؛ شاخص اصلی سلامت بازار دارایی‌های دیجیتال و پرتماشاگرترین دارایی این تابلو. قیمت از CoinGecko، یکی از معتبرترین مرجع‌های عمومی دادهٔ رمزارز، دریافت می‌شود.",
    sourceName: "CoinGecko",
    sourceUrl: "https://www.coingecko.com/",
  },
  {
    id: "eth",
    name: "اتریوم",
    symbol: "ETH / USD",
    market: "crypto",
    unit: "دلار",
    decimals: 2,
    seed: 3462.5,
    vol: 0.0038,
    desc: "بستر قراردادهای هوشمند و دومین رمزارز بزرگ جهان؛ نبض اکوسیستم دیفای، NFT و برنامه‌های غیرمتمرکز. تغییرات ۲۴ ساعتهٔ آن نیز همراه با قیمت لحظه‌ای از CoinGecko می‌آید.",
    sourceName: "CoinGecko",
    sourceUrl: "https://www.coingecko.com/",
  },
  {
    id: "xau",
    name: "اونس جهانی طلا",
    symbol: "XAU / USD",
    market: "metals",
    unit: "دلار / اونس",
    decimals: 2,
    seed: 2687.4,
    vol: 0.0011,
    desc: "هر اونس تروآی طلای جهانی؛ سنتی‌ترین پناهگاه امن سرمایه‌گذاران و معیار سنجش ترس و تورم در اقتصاد جهان. در صورت دسترس‌نبودن Gold-API، قیمت توکن PAXG (هر توکن معادل یک اونس طلای شمش) جایگزین می‌شود.",
    sourceName: "Gold-API",
    sourceUrl: "https://www.gold-api.com/",
  },
  {
    id: "eurusd",
    name: "یورو به دلار",
    symbol: "EUR / USD",
    market: "forex",
    unit: "نرخ برابری",
    decimals: 4,
    seed: 1.0846,
    vol: 0.00035,
    desc: "نرخ برابری یورو در برابر دلار آمریکا؛ پرمعامله‌ترین جفت‌ارز جهان و دماسنج تقابل اقتصاد اروپا و آمریکا. نرخ رسمی از Frankfurter بر پایهٔ نرخ مرجع بانک مرکزی اروپا (ECB) محاسبه می‌شود.",
    sourceName: "Frankfurter · ECB",
    sourceUrl: "https://www.frankfurter.dev/",
  },
  {
    id: "gbpusd",
    name: "پوند به دلار",
    symbol: "GBP / USD",
    market: "forex",
    unit: "نرخ برابری",
    decimals: 4,
    seed: 1.2731,
    vol: 0.00035,
    desc: "نرخ برابری پوند انگلستان در برابر دلار؛ جفت‌ارزی کلاسیک با سابقه‌ای به بلندای تاریخ بازارهای ارز که حساسیت زیادی به سیاست‌های بانک انگلستان دارد.",
    sourceName: "Frankfurter · ECB",
    sourceUrl: "https://www.frankfurter.dev/",
  },
];

/* ------------------------------------------------------------------ */
/* live state                                                          */
/* ------------------------------------------------------------------ */

export interface PricePoint {
  t: number;
  p: number;
}

export interface AssetLive {
  price: number;
  prevPrice: number | null;
  change24h: number | null;
  source: string;
  history: PricePoint[];
  flash: "up" | "down" | null;
  flashKey: number;
}

export interface Quote {
  price: number;
  change24h: number | null;
  source: string;
}

/* ------------------------------------------------------------------ */
/* fetching                                                            */
/* ------------------------------------------------------------------ */

async function getJSON(url: string, ms = 8000): Promise<unknown> {
  const ctrl = new AbortController();
  const timer = setTimeout(() => ctrl.abort(), ms);
  try {
    const res = await fetch(url, { signal: ctrl.signal });
    if (!res.ok) throw new Error(`HTTP ${res.status}`);
    return await res.json();
  } finally {
    clearTimeout(timer);
  }
}

const COINGECKO_URL =
  "https://api.coingecko.com/api/v3/simple/price?ids=bitcoin,ethereum,pax-gold&vs_currencies=usd&include_24hr_change=true";
const FRANKFURTER_URL = "https://api.frankfurter.dev/v1/latest?from=USD&to=EUR,GBP";
const GOLD_API_URL = "https://api.gold-api.com/price/XAU";

export async function fetchQuotes(): Promise<Partial<Record<AssetId, Quote>>> {
  const out: Partial<Record<AssetId, Quote>> = {};

  const [cg, fx, gold] = await Promise.allSettled([
    getJSON(COINGECKO_URL),
    getJSON(FRANKFURTER_URL),
    getJSON(GOLD_API_URL),
  ]);

  if (cg.status === "fulfilled") {
    const d = cg.value as Record<string, { usd?: number; usd_24h_change?: number }> | null;
    if (typeof d?.bitcoin?.usd === "number") {
      out.btc = {
        price: d.bitcoin.usd,
        change24h: d.bitcoin.usd_24h_change ?? null,
        source: "CoinGecko",
      };
    }
    if (typeof d?.ethereum?.usd === "number") {
      out.eth = {
        price: d.ethereum.usd,
        change24h: d.ethereum.usd_24h_change ?? null,
        source: "CoinGecko",
      };
    }
    // fallback for gold: PAXG token — 1 token = 1 troy ounce of gold
    if (gold.status !== "fulfilled" && typeof d?.["pax-gold"]?.usd === "number") {
      out.xau = { price: d["pax-gold"].usd, change24h: null, source: "CoinGecko · PAXG" };
    }
  }

  if (gold.status === "fulfilled") {
    const d = gold.value as { price?: number } | null;
    if (typeof d?.price === "number") {
      out.xau = { price: d.price, change24h: null, source: "Gold-API" };
    }
  }

  if (fx.status === "fulfilled") {
    const rates = ((fx.value as { rates?: Record<string, number> })?.rates ?? {}) as Record<
      string,
      number
    >;
    if (typeof rates.EUR === "number" && rates.EUR > 0) {
      out.eurusd = { price: 1 / rates.EUR, change24h: null, source: "Frankfurter · ECB" };
    }
    if (typeof rates.GBP === "number" && rates.GBP > 0) {
      out.gbpusd = { price: 1 / rates.GBP, change24h: null, source: "Frankfurter · ECB" };
    }
  }

  return out;
}

/* ------------------------------------------------------------------ */
/* seeding & selectors                                                 */
/* ------------------------------------------------------------------ */

export function seedHistory(seed: number, vol: number, n = 42): PricePoint[] {
  const now = Date.now();
  const out: PricePoint[] = [{ t: now, p: seed }];
  let p = seed;
  for (let i = 1; i < n; i++) {
    p = p / (1 + (Math.random() - 0.5) * 2 * vol);
    out.unshift({ t: now - i * 60_000, p });
  }
  return out;
}

export function sessionChange(live: AssetLive): number {
  const first = live.history[0]?.p ?? live.price;
  if (!first) return 0;
  return ((live.price - first) / first) * 100;
}

export function historyStats(live: AssetLive) {
  const ps = live.history.map((h) => h.p);
  if (ps.length === 0) return { max: live.price, min: live.price, avg: live.price };
  const max = Math.max(...ps);
  const min = Math.min(...ps);
  const avg = ps.reduce((a, b) => a + b, 0) / ps.length;
  return { max, min, avg };
}

/* ------------------------------------------------------------------ */
/* Persian formatting                                                  */
/* ------------------------------------------------------------------ */

export function faNumber(x: number, decimals: number): string {
  return new Intl.NumberFormat("fa-IR", {
    minimumFractionDigits: decimals,
    maximumFractionDigits: decimals,
  }).format(x);
}

export function faPercent(x: number): string {
  const body = new Intl.NumberFormat("fa-IR", {
    minimumFractionDigits: 2,
    maximumFractionDigits: 2,
  }).format(Math.abs(x));
  const sign = x > 0 ? "+" : x < 0 ? "−" : "";
  return `${sign}${body}٪`;
}

export function faTime(t: number): string {
  return new Intl.DateTimeFormat("fa-IR", {
    hour: "2-digit",
    minute: "2-digit",
    second: "2-digit",
  }).format(new Date(t));
}
