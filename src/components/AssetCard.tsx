import type { ComponentType } from "react";
import {
  type AssetDef,
  type AssetId,
  type AssetLive,
  faNumber,
  faPercent,
  historyStats,
  MARKET_META,
} from "../lib/market";
import Sparkline from "./Sparkline";
import { IconBtc, IconEth, IconFx, IconGold, TriDown, TriUp } from "./icons";

const ICONS: Record<AssetId, ComponentType<{ className?: string }>> = {
  btc: IconBtc,
  eth: IconEth,
  xau: IconGold,
  eurusd: IconFx,
  gbpusd: IconFx,
};

function ChangeChip({
  pct,
  label,
}: {
  pct: number | null;
  label: string;
}) {
  if (pct === null) {
    return (
      <span className="inline-flex items-center gap-1.5 rounded-md border border-white/12 px-2 py-1 text-[11px] text-white/40">
        <span>—</span>
        <span>{label}</span>
      </span>
    );
  }
  const dir = pct > 0.0001 ? "up" : pct < -0.0001 ? "down" : "flat";
  const cls =
    dir === "up"
      ? "border-up/35 bg-up/10 text-up"
      : dir === "down"
        ? "border-down/35 bg-down/10 text-down"
        : "border-white/12 bg-white/5 text-white/50";
  return (
    <span className={`inline-flex items-center gap-1.5 rounded-md border px-2 py-1 text-[11px] tabular ${cls}`}>
      {dir === "up" && <TriUp className="h-[7px] w-[9px]" />}
      {dir === "down" && <TriDown className="h-[7px] w-[9px]" />}
      <span className="font-bold">{faPercent(pct)}</span>
      <span className="opacity-70">{label}</span>
    </span>
  );
}

interface AssetCardProps {
  def: AssetDef;
  live: AssetLive;
  index: number;
  featured?: boolean;
  onOpen: (id: AssetId) => void;
}

export default function AssetCard({ def, live, index, featured = false, onOpen }: AssetCardProps) {
  const meta = MARKET_META[def.market];
  const Icon = ICONS[def.id];
  const momentPct =
    live.prevPrice !== null && live.prevPrice !== 0
      ? ((live.price - live.prevPrice) / live.prevPrice) * 100
      : null;
  const stats = featured ? historyStats(live) : null;
  const sparkValues = live.history.slice(featured ? -60 : -45).map((h) => h.p);

  return (
    <button
      type="button"
      onClick={() => onOpen(def.id)}
      title="مشاهدهٔ جزئیات"
      className={`mount-anim group relative flex w-full flex-col overflow-hidden rounded-xl border border-white/8 bg-gradient-to-b from-ink-850 to-ink-900 text-right transition-all duration-300 hover:-translate-y-1 hover:border-gold-400/40 hover:shadow-[0_20px_55px_-18px_rgba(232,182,76,0.35)] focus-visible:outline-2 focus-visible:outline-offset-2 focus-visible:outline-gold-400 ${
        featured ? "p-6 lg:col-span-2" : "p-5"
      }`}
      style={{ animationDelay: `${140 + index * 90}ms` }}
    >
      <span
        className="absolute inset-x-0 top-0 h-[3px] opacity-70"
        style={{ background: `linear-gradient(to left, transparent, ${meta.color}, transparent)` }}
      />
      <span
        className="pointer-events-none absolute -left-16 -top-16 h-44 w-44 rounded-full opacity-0 blur-3xl transition-opacity duration-500 group-hover:opacity-20"
        style={{ background: meta.color }}
      />

      <div className="flex items-start justify-between gap-3">
        <div className="flex items-center gap-3">
          <span
            className="grid h-11 w-11 shrink-0 place-items-center rounded-lg border border-white/10 bg-ink-800 transition-transform duration-300 group-hover:scale-110"
            style={{ color: meta.color }}
          >
            <Icon className="h-6 w-6" />
          </span>
          <span>
            <span className={`block font-display leading-tight text-paper ${featured ? "text-2xl md:text-3xl" : "text-xl"}`}>
              {def.name}
            </span>
            <span className="mt-0.5 block text-[11px] tracking-widest text-white/40 tabular">
              {def.symbol}
            </span>
          </span>
        </div>
        <span
          className="shrink-0 rounded-md border px-2.5 py-1 text-[11px] font-bold"
          style={{
            color: meta.color,
            background: `${meta.color}14`,
            borderColor: `${meta.color}3d`,
          }}
        >
          {meta.label}
        </span>
      </div>

      <div className="mt-5 flex flex-wrap items-end justify-between gap-x-4 gap-y-3">
        <div>
          <div
            key={live.flashKey}
            className={`-mx-2 rounded-lg px-2 py-1 ${
              live.flash === "up" ? "flash-up" : live.flash === "down" ? "flash-down" : ""
            }`}
          >
            <span
              className={`font-display leading-none text-paper tabular ${
                featured ? "text-5xl md:text-6xl" : "text-[32px]"
              }`}
            >
              {faNumber(live.price, def.decimals)}
            </span>
            <span className="mr-2 text-xs text-white/45">{def.unit}</span>
          </div>
          <div className="mt-1.5 text-[11px] text-white/35">
            منبع: <span className="text-white/55">{live.source}</span>
          </div>
        </div>
        <div className="flex flex-col items-start gap-1.5">
          <ChangeChip pct={momentPct} label="لحظه‌ای" />
          {live.change24h !== null && <ChangeChip pct={live.change24h} label="۲۴ ساعته" />}
        </div>
      </div>

      <div className="mt-5">
        <Sparkline
          values={sparkValues}
          width={featured ? 600 : 300}
          height={featured ? 120 : 56}
          area={featured}
          strokeWidth={featured ? 2.2 : 1.8}
          className="h-auto w-full"
        />
        <div className="mt-2 flex items-center justify-between text-[10px] text-white/30">
          <span>{featured ? "۶۰ دقیقهٔ اخیر" : "۴۵ دقیقهٔ اخیر"}</span>
          <span className="opacity-0 transition-opacity duration-300 group-hover:opacity-100 text-gold-300/80">
            برای جزئیات کلیک کنید ←
          </span>
        </div>
      </div>

      {stats && (
        <div className="mt-5 grid grid-cols-3 gap-3 border-t border-white/8 pt-4">
          {[
            { label: "اوج نشست", value: stats.max, cls: "text-up" },
            { label: "کف نشست", value: stats.min, cls: "text-down" },
            { label: "میانگین", value: stats.avg, cls: "text-gold-300" },
          ].map((s) => (
            <div key={s.label} className="rounded-lg bg-ink-800/60 px-3 py-2.5">
              <div className="text-[10px] text-white/40">{s.label}</div>
              <div className={`mt-1 font-display text-lg leading-none tabular ${s.cls}`}>
                {faNumber(s.value, def.decimals)}
              </div>
            </div>
          ))}
        </div>
      )}
    </button>
  );
}
