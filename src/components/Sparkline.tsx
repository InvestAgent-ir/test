import { useId } from "react";

interface SparklineProps {
  values: number[];
  width?: number;
  height?: number;
  area?: boolean;
  strokeWidth?: number;
  className?: string;
}

export default function Sparkline({
  values,
  width = 300,
  height = 64,
  area = false,
  strokeWidth = 2,
  className = "",
}: SparklineProps) {
  const rawId = useId();
  const gradId = `g${rawId.replace(/[^a-zA-Z0-9]/g, "")}`;

  if (values.length < 2) {
    return (
      <svg viewBox={`0 0 ${width} ${height}`} className={className} aria-hidden="true">
        <line
          x1="0"
          y1={height / 2}
          x2={width}
          y2={height / 2}
          stroke="rgba(232,182,76,0.35)"
          strokeDasharray="4 5"
          vectorEffect="non-scaling-stroke"
        />
      </svg>
    );
  }

  const pad = strokeWidth + 2;
  const min = Math.min(...values);
  const max = Math.max(...values);
  const span = max - min || 1;

  const pts = values.map((v, i) => {
    const x = (i / (values.length - 1)) * width;
    const y = pad + (1 - (v - min) / span) * (height - pad * 2);
    return [x, y] as const;
  });

  const d = pts
    .map(([x, y], i) => `${i === 0 ? "M" : "L"}${x.toFixed(1)},${y.toFixed(1)}`)
    .join(" ");
  const up = values[values.length - 1] >= values[0];
  const color = up ? "#35d492" : "#f65f7c";
  const areaD = `${d} L${width},${height} L0,${height} Z`;
  const last = pts[pts.length - 1];

  return (
    <svg viewBox={`0 0 ${width} ${height}`} className={className} aria-hidden="true">
      {area && (
        <>
          <defs>
            <linearGradient id={gradId} x1="0" y1="0" x2="0" y2="1">
              <stop offset="0%" stopColor={color} stopOpacity="0.26" />
              <stop offset="100%" stopColor={color} stopOpacity="0" />
            </linearGradient>
          </defs>
          <path d={areaD} fill={`url(#${gradId})`} />
        </>
      )}
      <path
        d={d}
        fill="none"
        stroke={color}
        strokeWidth={strokeWidth}
        strokeLinejoin="round"
        strokeLinecap="round"
        pathLength={1}
        className="spark-draw"
        vectorEffect="non-scaling-stroke"
      />
      <circle cx={last[0]} cy={last[1]} r={strokeWidth + 1.6} fill={color} opacity="0.9" />
      <circle
        cx={last[0]}
        cy={last[1]}
        r={strokeWidth + 4.5}
        fill="none"
        stroke={color}
        strokeOpacity="0.35"
      />
    </svg>
  );
}
