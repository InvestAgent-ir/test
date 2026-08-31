import { useCallback, useEffect, useRef, useState } from "react";
import {
  ASSETS,
  type AssetId,
  type AssetLive,
  faNumber,
  faTime,
  fetchQuotes,
  MARKET_META,
  type Quote,
  seedHistory,
} from "./lib/market";
import AssetCard from "./components/AssetCard";
import DetailModal from "./components/DetailModal";
import Ticker from "./components/Ticker";
import { IconExternal, IconRefresh, PulseLogo } from "./components/icons";

const REFRESH_S = 60;

type Status = "connecting" | "live" | "demo";

function initAssets(): Record<AssetId, AssetLive> {
  const rec = {} as Record<AssetId, AssetLive>;
  for (const a of ASSETS) {
    rec[a.id] = {
      price: a.seed,
      prevPrice: null,
      change24h: null,
      source: "دادهٔ نمونه",
      history: seedHistory(a.seed, a.vol),
      flash: null,
      flashKey: 0,
    };
  }
  return rec;
}

function CountdownRing({ value }: { value: number }) {
  const r = 15;
  const c = 2 * Math.PI * r;
  const off = c * (1 - value / REFRESH_S);
  return (
    <div className="relative h-11 w-11 shrink-0" title="ثانیه‌های مانده تا بروزرسانی بعدی">
      <svg viewBox="0 0 40 40" className="h-11 w-11 -rotate-90">
        <circle cx="20" cy="20" r={r} fill="none" stroke="rgba(232,182,76,0.15)" strokeWidth="3" />
        <circle
          cx="20"
          cy="20"
          r={r}
          fill="none"
          stroke="#e8b64c"
          strokeWidth="3"
          strokeLinecap="round"
          strokeDasharray={c}
          strokeDashoffset={off}
          style={{ transition: "stroke-dashoffset 1s linear" }}
        />
      </svg>
      <span className="absolute inset-0 grid place-items-center font-display text-sm leading-none text-gold-300 tabular">
        {faNumber(value, 0)}
      </span>
    </div>
  );
}

function useReveal<T extends HTMLElement>() {
  const ref = useRef<T | null>(null);
  useEffect(() => {
    const el = ref.current;
    if (!el) return;
    const io = new IntersectionObserver(
      (entries) => {
        for (const e of entries) {
          if (e.isIntersecting) {
            el.classList.add("in");
            io.disconnect();
          }
        }
      },
      { threshold: 0.12 }
    );
    io.observe(el);
    return () => io.disconnect();
  }, []);
  return ref;
}

const SOURCES = [
  {
    name: "CoinGecko",
    url: "https://www.coingecko.com/",
    covers: "بیت‌کوین · اتریوم · (PAXG پشتیبان طلا)",
    desc: "مرجع جهانی دادهٔ رمزارزها؛ قیمت لحظه‌ای به‌همراه تغییر ۲۴ ساعته، با دسترسی عمومی و بدون نیاز به کلید.",
  },
  {
    name: "Gold-API",
    url: "https://www.gold-api.com/",
    covers: "اونس جهانی طلا",
    desc: "قیمت زندهٔ فلزات گرانبها؛ در صورت دسترس‌نبودن، به‌طور خودکار از قیمت توکن PAXG (معادل یک اونس طلای شمش) استفاده می‌شود.",
  },
  {
    name: "Frankfurter · ECB",
    url: "https://www.frankfurter.dev/",
    covers: "یورو · پوند",
    desc: "نرخ‌های رسمی ارز بر پایهٔ نرخ مرجع بانک مرکزی اروپا؛ این نرخ‌ها روزانه منتشر می‌شوند و مبنای محاسبهٔ جفت‌ارزها قرار می‌گیرند.",
  },
];

export default function App() {
  const [assets, setAssets] = useState<Record<AssetId, AssetLive>>(initAssets);
  const [status, setStatus] = useState<Status>("connecting");
  const [lastUpdate, setLastUpdate] = useState<number | null>(null);
  const [countdown, setCountdown] = useState(REFRESH_S);
  const [spinning, setSpinning] = useState(false);
  const [selected, setSelected] = useState<AssetId | null>(null);

  const refresh = useCallback(async (manual = false) => {
    if (manual) setSpinning(true);
    let quotes: Partial<Record<AssetId, Quote>> = {};
    try {
      quotes = await fetchQuotes();
    } catch {
      quotes = {};
    }
    const ids = Object.keys(quotes) as AssetId[];
    const now = Date.now();

    if (ids.length > 0) {
      setAssets((prev) => {
        const next = { ...prev };
        for (const id of ids) {
          const q = quotes[id];
          if (!q) continue;
          const cur = prev[id];
          const flash: AssetLive["flash"] =
            q.price > cur.price ? "up" : q.price < cur.price ? "down" : null;
          next[id] = {
            price: q.price,
            prevPrice: cur.price,
            change24h: q.change24h,
            source: q.source,
            history: [...cur.history, { t: now, p: q.price }].slice(-90),
            flash,
            flashKey: cur.flashKey + 1,
          };
        }
        return next;
      });
      setStatus("live");
      setLastUpdate(now);
    } else {
      setStatus("demo");
    }
    setSpinning(false);
    if (manual) setCountdown(REFRESH_S);
  }, []);

  const refreshRef = useRef(refresh);
  useEffect(() => {
    refreshRef.current = refresh;
  });

  useEffect(() => {
    void refreshRef.current();
    const id = setInterval(() => {
      setCountdown((c) => {
        if (c <= 1) {
          void refreshRef.current();
          return REFRESH_S;
        }
        return c - 1;
      });
    }, 1000);
    return () => clearInterval(id);
  }, []);

  const upCount = ASSETS.filter((a) => assets[a.id].flash === "up").length;
  const downCount = ASSETS.filter((a) => assets[a.id].flash === "down").length;
  const flatCount = ASSETS.length - upCount - downCount;

  const selectedDef = selected ? ASSETS.find((a) => a.id === selected) ?? null : null;

  const sourcesRef = useReveal<HTMLElement>();
  const footerRef = useReveal<HTMLElement>();

  return (
    <div className="relative min-h-screen">
      {/* -------- ambient background -------- */}
      <div className="pointer-events-none fixed inset-0 z-0" aria-hidden="true">
        <div className="absolute inset-0 grid-lines" />
        <div
          className="glow-orb absolute -top-36 right-[8%] h-[420px] w-[420px] rounded-full blur-[130px]"
          style={{ background: "rgba(232,182,76,0.16)" }}
        />
        <div
          className="glow-orb absolute -bottom-44 left-[4%] h-[460px] w-[460px] rounded-full blur-[140px]"
          style={{ background: "rgba(86,200,180,0.11)", animationDelay: "-5s" }}
        />
        <div className="noise-overlay absolute inset-0" />
      </div>

      <div className="relative z-10">
        <Ticker live={assets} />

        {/* -------- header -------- */}
        <header className="mx-auto flex w-full max-w-6xl flex-wrap items-center justify-between gap-x-6 gap-y-5 px-4 pt-8 sm:px-6">
          <div className="flex items-center gap-3.5">
            <PulseLogo className="h-13 w-13 shrink-0" />
            <div>
              <h1 className="font-display text-3xl leading-none text-paper sm:text-4xl">
                نبض <span className="text-gold-400">بازار</span>
              </h1>
              <p className="mt-1.5 text-xs text-white/45 sm:text-[13px]">
                تابلوی زندهٔ پنج دارایی کلیدی در سه بازار جهانی
              </p>
            </div>
          </div>

          <div className="flex flex-wrap items-center gap-x-4 gap-y-3">
            <span
              className={`inline-flex items-center gap-2 rounded-full border px-3.5 py-1.5 text-xs font-bold ${
                status === "live"
                  ? "border-up/35 bg-up/10 text-up"
                  : status === "demo"
                    ? "border-gold-400/40 bg-gold-400/10 text-gold-300"
                    : "border-white/15 bg-white/5 text-white/55"
              }`}
            >
              <span
                className={`h-2 w-2 rounded-full ${
                  status === "live"
                    ? "live-dot-ping bg-up"
                    : status === "demo"
                      ? "live-dot bg-gold-400"
                      : "live-dot bg-white/50"
                }`}
              />
              {status === "live" ? "زنده" : status === "demo" ? "دادهٔ نمونه" : "در حال اتصال…"}
            </span>

            <span className="hidden text-xs text-white/40 md:block">
              آخرین بروزرسانی:{" "}
              <span className="font-bold text-white/70 tabular">
                {lastUpdate ? faTime(lastUpdate) : "—"}
              </span>
            </span>

            <CountdownRing value={countdown} />

            <button
              type="button"
              onClick={() => {
                setCountdown(REFRESH_S);
                void refresh(true);
              }}
              className="inline-flex h-11 items-center gap-2 rounded-lg border border-gold-400/45 bg-gold-400/10 px-4 text-sm font-bold text-gold-300 transition hover:bg-gold-400/20 active:scale-95"
            >
              <IconRefresh className={`h-4 w-4 ${spinning ? "spinning" : ""}`} />
              بروزرسانی
            </button>
          </div>
        </header>

        {/* -------- offline banner -------- */}
        {status === "demo" && (
          <div className="mt-6 border-y border-gold-400/25 bg-gold-400/8">
            <p className="mx-auto max-w-6xl px-4 py-2.5 text-[13px] leading-6 text-gold-300/90 sm:px-6">
              <span className="font-black">توجه:</span> اتصال به منابع رسمی برقرار نشد؛ داده‌های
              نمونه نمایش داده می‌شود و در پایان هر چرخهٔ ۶۰ ثانیه‌ای دوباره تلاش خواهد شد.
            </p>
          </div>
        )}

        <main className="mx-auto w-full max-w-6xl px-4 sm:px-6">
          {/* -------- intro line -------- */}
          <div className="mt-10 flex flex-wrap items-end justify-between gap-4">
            <div>
              <div className="text-[11px] font-bold tracking-[0.25em] text-gold-400/80">
                تابلوی اصلی
              </div>
              <h2 className="mt-2 font-display text-4xl leading-tight text-paper sm:text-5xl">
                پنج دارایی، سه بازار، یک نگاه
              </h2>
            </div>
            <div className="flex items-center gap-4 pb-1 text-[11px] text-white/45">
              <span className="inline-flex items-center gap-1.5">
                <span className="h-2 w-2 rounded-full bg-up" /> صعودی
              </span>
              <span className="inline-flex items-center gap-1.5">
                <span className="h-2 w-2 rounded-full bg-down" /> نزولی
              </span>
              <span className="hidden items-center gap-1.5 sm:inline-flex">
                <span className="h-2 w-2 rounded-full bg-white/35" /> بدون تغییر
              </span>
            </div>
          </div>

          {/* -------- summary strip -------- */}
          <div className="mt-6 flex flex-wrap items-center gap-x-3 gap-y-2 text-xs">
            {(Object.keys(MARKET_META) as (keyof typeof MARKET_META)[]).map((m) => (
              <span
                key={m}
                className="inline-flex items-center gap-2 rounded-full border border-white/10 bg-ink-850/80 px-3.5 py-1.5 text-white/60"
              >
                <span
                  className="h-2 w-2 rotate-45"
                  style={{ background: MARKET_META[m].color }}
                />
                {MARKET_META[m].label}
                <span className="text-white/35 tabular">
                  {faNumber(ASSETS.filter((a) => a.market === m).length, 0)} دارایی
                </span>
              </span>
            ))}
            <span className="mr-auto inline-flex items-center gap-2 rounded-full border border-white/10 bg-ink-850/80 px-3.5 py-1.5 text-white/60 tabular">
              در آخرین چرخه:
              <span className="font-bold text-up">{faNumber(upCount, 0)} صعودی</span>
              <span className="text-white/25">·</span>
              <span className="font-bold text-down">{faNumber(downCount, 0)} نزولی</span>
              <span className="text-white/25">·</span>
              <span className="text-white/45">{faNumber(flatCount, 0)} بدون تغییر</span>
            </span>
          </div>

          {/* -------- cards grid -------- */}
          <div className="mt-6 grid grid-cols-1 gap-4 md:grid-cols-2 lg:grid-cols-3">
            {ASSETS.map((def, i) => (
              <AssetCard
                key={def.id}
                def={def}
                live={assets[def.id]}
                index={i}
                featured={def.id === "btc"}
                onOpen={setSelected}
              />
            ))}
          </div>

          {/* -------- sources -------- */}
          <section ref={sourcesRef} className="reveal mt-16 pb-4">
            <div className="text-[11px] font-bold tracking-[0.25em] text-gold-400/80">
              شفافیت داده
            </div>
            <h2 className="mt-2 font-display text-3xl text-paper sm:text-4xl">منابع داده</h2>
            <p className="mt-2 max-w-2xl text-sm leading-7 text-white/50">
              همهٔ قیمت‌ها هر ۶۰ ثانیه به‌صورت هم‌زمان از سه API عمومی و رسمی دریافت می‌شوند؛ بدون
              کلید، بدون واسطه و با مکانیزم جایگزین خودکار برای طلا.
            </p>
            <div className="mt-6 overflow-hidden rounded-xl border border-white/8 bg-ink-850/60">
              {SOURCES.map((s, i) => (
                <div
                  key={s.name}
                  className={`flex flex-wrap items-center justify-between gap-x-6 gap-y-3 px-5 py-5 transition-colors hover:bg-ink-800/50 ${
                    i > 0 ? "border-t border-white/8" : ""
                  }`}
                >
                  <div className="min-w-[240px] flex-1">
                    <div className="flex items-center gap-3">
                      <span className="font-display text-xl text-gold-300">{s.name}</span>
                      <span className="rounded-md border border-white/12 bg-white/5 px-2 py-0.5 text-[10px] text-white/50">
                        {s.covers}
                      </span>
                    </div>
                    <p className="mt-1.5 text-[13px] leading-6 text-white/50">{s.desc}</p>
                  </div>
                  <a
                    href={s.url}
                    target="_blank"
                    rel="noopener noreferrer"
                    className="inline-flex items-center gap-2 rounded-lg border border-white/12 px-3.5 py-2 text-xs font-bold text-white/60 transition hover:border-gold-400/45 hover:text-gold-300"
                  >
                    <span dir="ltr">{s.url.replace("https://", "")}</span>
                    <IconExternal className="h-3.5 w-3.5" />
                  </a>
                </div>
              ))}
            </div>
          </section>
        </main>

        {/* -------- footer -------- */}
        <footer ref={footerRef} className="reveal mt-14 border-t border-white/8 bg-ink-900/60">
          <div className="mx-auto flex w-full max-w-6xl flex-wrap items-center justify-between gap-x-8 gap-y-4 px-4 py-8 sm:px-6">
            <div className="max-w-xl text-[12px] leading-6 text-white/40">
              قیمت‌ها صرفاً جنبهٔ اطلاع‌رسانی دارند و مبنایی برای معامله نیستند. در صورت قطعی
              اینترنت، آخرین داده‌های معتبر با برچسب «دادهٔ نمونه» نمایش داده می‌شوند و تلاش برای
              اتصال ادامه می‌یابد.
            </div>
            <div className="flex items-center gap-3">
              <PulseLogo className="h-8 w-8" />
              <div>
                <div className="font-display text-lg leading-none text-paper">
                  نبض <span className="text-gold-400">بازار</span>
                </div>
                <div className="mt-1 text-[10px] text-white/35 tabular">
                  چرخهٔ بروزرسانی: هر {faNumber(REFRESH_S, 0)} ثانیه — ۱۴۰۴
                </div>
              </div>
            </div>
          </div>
        </footer>
      </div>

      {selectedDef && (
        <DetailModal
          def={selectedDef}
          live={assets[selectedDef.id]}
          onClose={() => setSelected(null)}
        />
      )}
    </div>
  );
}
