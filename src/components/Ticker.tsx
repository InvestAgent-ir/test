import {
  ASSETS,
  type AssetId,
  type AssetLive,
  faNumber,
  faPercent,
  MARKET_META,
  sessionChange,
} from "../lib/market";
import { TriDown, TriUp } from "./icons";

interface TickerProps {
  live: Record<AssetId, AssetLive>;
}

export default function Ticker({ live }: TickerProps) {
  const items = ASSETS.map((def) => {
    const l = live[def.id];
    const pct = l.change24h ?? sessionChange(l);
    const dir: "up" | "down" | "flat" =
      pct > 0.0001 ? "up" : pct < -0.0001 ? "down" : "flat";
    return { def, l, pct, dir };
  });

  const row = (prefix: string) =>
    items.map(({ def, l, pct, dir }) => (
      <span
        key={`${prefix}-${def.id}`}
        className="mx-1 inline-flex items-center gap-2.5 whitespace-nowrap px-4 py-2 text-[13px]"
      >
        <span
          className="inline-block h-2 w-2 rotate-45"
          style={{ background: MARKET_META[def.market].color }}
        />
        <span className="font-bold text-paper">{def.name}</span>
        <span className="text-[10px] tracking-wider text-white/35">{def.symbol}</span>
        <span className="font-display text-[15px] leading-none text-gold-300 tabular">
          {faNumber(l.price, def.decimals)}
        </span>
        <span
          className={`inline-flex items-center gap-1 text-[11px] tabular ${
            dir === "up" ? "text-up" : dir === "down" ? "text-down" : "text-white/40"
          }`}
        >
          {dir === "up" && <TriUp className="h-[7px] w-[9px]" />}
          {dir === "down" && <TriDown className="h-[7px] w-[9px]" />}
          {faPercent(pct)}
        </span>
        <span className="text-gold-400/25">✦</span>
      </span>
    ));

  return (
    <div
      className="ticker relative overflow-hidden border-b border-gold-400/15 bg-ink-900/95"
      dir="ltr"
    >
      <div className="ticker-track">
        {row("a")}
        {row("b")}
      </div>
      <span className="pointer-events-none absolute inset-y-0 left-0 z-10 w-16 bg-gradient-to-r from-ink-950 to-transparent" />
      <span className="pointer-events-none absolute inset-y-0 right-0 z-10 w-16 bg-gradient-to-l from-ink-950 to-transparent" />
    </div>
  );
}
