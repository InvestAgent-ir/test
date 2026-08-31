import { useEffect } from "react";
import {
  type AssetDef,
  type AssetLive,
  faNumber,
  faPercent,
  faTime,
  historyStats,
  MARKET_META,
  sessionChange,
} from "../lib/market";
import Sparkline from "./Sparkline";
import { IconClose, IconExternal, TriDown, TriUp } from "./icons";

interface DetailModalProps {
  def: AssetDef;
  live: AssetLive;
  onClose: () => void;
}

export default function DetailModal({ def, live, onClose }: DetailModalProps) {
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if (e.key === "Escape") onClose();
    };
    window.addEventListener("keydown", onKey);
    document.body.style.overflow = "hidden";
    return () => {
      window.removeEventListener("keydown", onKey);
      document.body.style.overflow = "";
    };
  }, [onClose]);

  const meta = MARKET_META[def.market];
  const stats = historyStats(live);
  const sPct = sessionChange(live);
  const sDir = sPct > 0.0001 ? "up" : sPct < -0.0001 ? "down" : "flat";
  const lastT = live.history[live.history.length - 1]?.t ?? Date.now();

  return (
    <div
      className="fixed inset-0 z-50 flex items-end justify-center p-3 sm:items-center sm:p-6"
      role="dialog"
      aria-modal="true"
      aria-label={`جزئیات ${def.name}`}
    >
      <div
        className="absolute inset-0 bg-ink-950/85 backdrop-blur-[3px]"
        onClick={onClose}
      />
      <div className="modal-pop relative max-h-[92vh] w-full max-w-2xl overflow-y-auto rounded-2xl border border-gold-400/25 bg-ink-850 shadow-[0_35px_90px_-20px_rgba(0,0,0,0.85)]">
        <span
          className="absolute inset-x-0 top-0 h-1"
          style={{ background: `linear-gradient(to left, transparent, ${meta.color}, transparent)` }}
        />

        <div className="p-6 sm:p-8">
          <div className="flex items-start justify-between gap-4">
            <div className="flex items-center gap-3.5">
              <span
                className="grid h-14 w-14 shrink-0 place-items-center rounded-xl border border-white/10 bg-ink-800 text-2xl"
                style={{ color: meta.color }}
              >
                <span className="font-display leading-none">{def.symbol.slice(0, 3)}</span>
              </span>
              <div>
                <h2 className="font-display text-3xl leading-tight text-paper">{def.name}</h2>
                <div className="mt-1 flex items-center gap-2">
                  <span
                    className="rounded-md border px-2 py-0.5 text-[10px] font-bold"
                    style={{
                      color: meta.color,
                      background: `${meta.color}14`,
                      borderColor: `${meta.color}3d`,
                    }}
                  >
                    {meta.label}
                  </span>
                  <span className="text-[11px] tracking-widest text-white/40 tabular">
                    {def.symbol}
                  </span>
                </div>
              </div>
            </div>
            <button
              type="button"
              onClick={onClose}
              aria-label="بستن"
              className="grid h-10 w-10 shrink-0 place-items-center rounded-lg border border-white/12 text-white/60 transition hover:border-down/50 hover:text-down"
            >
              <IconClose className="h-4.5 w-4.5" />
            </button>
          </div>

          <div className="mt-6 flex flex-wrap items-end justify-between gap-4">
            <div>
              <div className="font-display text-5xl leading-none text-paper tabular sm:text-6xl">
                {faNumber(live.price, def.decimals)}
              </div>
              <div className="mt-2 text-xs text-white/45">{def.unit}</div>
            </div>
            <span
              className={`inline-flex items-center gap-2 rounded-lg border px-3 py-2 text-sm tabular ${
                sDir === "up"
                  ? "border-up/35 bg-up/10 text-up"
                  : sDir === "down"
                    ? "border-down/35 bg-down/10 text-down"
                    : "border-white/12 bg-white/5 text-white/50"
              }`}
            >
              {sDir === "up" && <TriUp className="h-2 w-2.5" />}
              {sDir === "down" && <TriDown className="h-2 w-2.5" />}
              <span className="font-bold">{faPercent(sPct)}</span>
              <span className="opacity-75">از آغاز نشست</span>
            </span>
          </div>

          <div className="mt-6 overflow-hidden rounded-xl border border-white/8 bg-ink-900/70 p-3">
            <Sparkline
              values={live.history.map((h) => h.p)}
              width={640}
              height={190}
              area
              strokeWidth={2.2}
              className="h-auto w-full"
            />
            <div className="mt-2 flex items-center justify-between px-1 text-[10px] text-white/30">
              <span>نمودار قیمت در طول نشست (هر نقطه، یک بروزرسانی)</span>
              <span className="tabular">{faNumber(live.history.length, 0)} نمونه</span>
            </div>
          </div>

          <div className="mt-5 grid grid-cols-2 gap-3 sm:grid-cols-4">
            {[
              { label: "اوج نشست", value: faNumber(stats.max, def.decimals), cls: "text-up" },
              { label: "کف نشست", value: faNumber(stats.min, def.decimals), cls: "text-down" },
              { label: "میانگین", value: faNumber(stats.avg, def.decimals), cls: "text-gold-300" },
              { label: "آخرین بروزرسانی", value: faTime(lastT), cls: "text-paper" },
            ].map((s) => (
              <div key={s.label} className="rounded-lg border border-white/8 bg-ink-800/60 px-3 py-2.5">
                <div className="text-[10px] text-white/40">{s.label}</div>
                <div className={`mt-1 font-display text-lg leading-none tabular ${s.cls}`}>
                  {s.value}
                </div>
              </div>
            ))}
          </div>

          <p className="mt-6 text-sm leading-7 text-white/65">{def.desc}</p>

          <div className="mt-6 flex flex-wrap items-center justify-between gap-3 border-t border-white/8 pt-5">
            <div className="text-xs text-white/40">
              منبع داده: <span className="font-bold text-white/70">{live.source}</span>
            </div>
            <a
              href={def.sourceUrl}
              target="_blank"
              rel="noopener noreferrer"
              className="inline-flex items-center gap-2 rounded-lg border border-gold-400/40 bg-gold-400/10 px-4 py-2 text-sm font-bold text-gold-300 transition hover:bg-gold-400/20 active:scale-95"
            >
              مشاهدهٔ منبع
              <IconExternal className="h-4 w-4" />
            </a>
          </div>
        </div>
      </div>
    </div>
  );
}
