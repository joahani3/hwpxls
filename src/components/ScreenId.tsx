import { useState, useCallback, useEffect, useRef } from "react";

interface Props {
  id: string;
  top?: number;
}

export function ScreenId({ id, top = 6 }: Props) {
  const [state, setState] = useState<"show" | "copied" | "hidden">("show");
  const timers = useRef<ReturnType<typeof setTimeout>[]>([]);

  // 언마운트 시 타이머 정리
  useEffect(() => () => { timers.current.forEach(clearTimeout); }, []);

  const handleClick = useCallback((e: React.MouseEvent) => {
    e.stopPropagation();
    navigator.clipboard.writeText(id).catch(() => {});
    setState("copied");
    timers.current.forEach(clearTimeout);
    timers.current = [
      setTimeout(() => setState("hidden"), 700),
      setTimeout(() => setState("show"), 4000),
    ];
  }, [id]);

  if (state === "hidden") return null;

  return (
    <div
      onClick={handleClick}
      style={{
        position: "absolute",
        top,
        right: 6,
        background: state === "copied" ? "rgba(34,197,94,0.75)" : "rgba(0,0,0,0.22)",
        color: "#fff",
        fontSize: 10,
        fontFamily: "monospace",
        fontWeight: 700,
        padding: "2px 8px",
        borderRadius: 4,
        cursor: "pointer",
        userSelect: "none",
        zIndex: 10,
        backdropFilter: "blur(3px)",
        letterSpacing: "0.1em",
        pointerEvents: "auto",
        transition: "background 0.15s",
        whiteSpace: "nowrap",
      }}
    >
      {state === "copied" ? "✓ 복사됨" : id}
    </div>
  );
}
