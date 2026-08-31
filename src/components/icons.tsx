interface IconProps {
  className?: string;
}

export function PulseLogo({ className = "" }: IconProps) {
  return (
    <svg viewBox="0 0 48 48" fill="none" className={className} aria-hidden="true">
      <rect
        x="2.5"
        y="2.5"
        width="43"
        height="43"
        rx="12"
        stroke="#e8b64c"
        strokeWidth="2"
        fill="rgba(232,182,76,0.08)"
      />
      <path
        d="M8 26h7l4-10 6 16 4-8h11"
        stroke="#e8b64c"
        strokeWidth="2.8"
        strokeLinecap="round"
        strokeLinejoin="round"
      />
    </svg>
  );
}

export function IconBtc({ className = "" }: IconProps) {
  return (
    <svg
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.7"
      strokeLinecap="round"
      strokeLinejoin="round"
      className={className}
      aria-hidden="true"
    >
      <circle cx="12" cy="12" r="9.1" opacity="0.4" />
      <path d="M9.4 7.6h4.1a2.2 2.2 0 0 1 0 4.4H9.4m0 0h4.8a2.25 2.25 0 0 1 0 4.5H9.4m0-8.9v8.9m1.7-11.2v2.3m0 6.6v2.3m2.5-11.2v2.3m0 6.6v2.3" />
    </svg>
  );
}

export function IconEth({ className = "" }: IconProps) {
  return (
    <svg
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.7"
      strokeLinecap="round"
      strokeLinejoin="round"
      className={className}
      aria-hidden="true"
    >
      <path d="M12 2.8 6.4 12.1l5.6 3.3 5.6-3.3L12 2.8Z" />
      <path d="m12 17.4-5.2-3 5.2 6.8 5.2-6.8-5.2 3Z" opacity="0.55" />
    </svg>
  );
}

export function IconGold({ className = "" }: IconProps) {
  return (
    <svg
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.7"
      strokeLinecap="round"
      strokeLinejoin="round"
      className={className}
      aria-hidden="true"
    >
      <path d="M9.2 5.6h5.6l1.9 3.6H7.3l1.9-3.6Z" />
      <path d="m5.2 11.2 5.3.01 1.7 3.5H3.5l1.7-3.51Z" opacity="0.75" />
      <path d="m13.5 11.2 5.3.01 1.7 3.5h-8.7l1.7-3.51Z" opacity="0.55" />
      <path d="M8 18.6h8" opacity="0.35" />
    </svg>
  );
}

export function IconFx({ className = "" }: IconProps) {
  return (
    <svg
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.7"
      strokeLinecap="round"
      strokeLinejoin="round"
      className={className}
      aria-hidden="true"
    >
      <path d="M4 8h13.2M14.5 4.8l3.2 3.2-3.2 3.2" />
      <path d="M20 16H6.8M9.5 19.2l-3.2-3.2 3.2-3.2" opacity="0.6" />
    </svg>
  );
}

export function IconRefresh({ className = "" }: IconProps) {
  return (
    <svg
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="2"
      strokeLinecap="round"
      strokeLinejoin="round"
      className={className}
      aria-hidden="true"
    >
      <path d="M20 12a8 8 0 1 1-2.34-5.66" />
      <path d="M20 3.8v4.5h-4.5" />
    </svg>
  );
}

export function IconClose({ className = "" }: IconProps) {
  return (
    <svg
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="2.2"
      strokeLinecap="round"
      className={className}
      aria-hidden="true"
    >
      <path d="M6 6l12 12M18 6 6 18" />
    </svg>
  );
}

export function IconExternal({ className = "" }: IconProps) {
  return (
    <svg
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.8"
      strokeLinecap="round"
      strokeLinejoin="round"
      className={className}
      aria-hidden="true"
    >
      <path d="M14 5h5v5M19 5l-8.2 8.2" />
      <path d="M19 13.6V18a1.4 1.4 0 0 1-1.4 1.4H6.4A1.4 1.4 0 0 1 5 18V6.9A1.4 1.4 0 0 1 6.4 5.5h4.4" />
    </svg>
  );
}

export function TriUp({ className = "" }: IconProps) {
  return (
    <svg viewBox="0 0 10 8" className={className} aria-hidden="true">
      <path d="M5 0l5 8H0L5 0Z" fill="currentColor" />
    </svg>
  );
}

export function TriDown({ className = "" }: IconProps) {
  return (
    <svg viewBox="0 0 10 8" className={className} aria-hidden="true">
      <path d="M5 8 0 0h10L5 8Z" fill="currentColor" />
    </svg>
  );
}
