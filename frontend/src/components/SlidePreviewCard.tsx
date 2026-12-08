import React, { useState } from "react";
import type { ChartSpec, ChartType, SlideSpec, ThemeSpec } from "../types";

interface SlidePreviewCardProps {
  slide: SlideSpec;
  index: number;
  total: number;
  theme: ThemeSpec;
  accentOverride?: string;
  onUpdate: (updated: SlideSpec) => void;
  onMove: (dir: -1 | 1) => void;
  onDelete: () => void;
}

const CHART_TYPE_OPTIONS: { value: ChartType; label: string }[] = [
  { value: "column", label: "Column Chart" },
  { value: "bar", label: "Horizontal Bar" },
  { value: "line", label: "Line Chart" },
  { value: "area", label: "Area Chart" },
  { value: "pie", label: "Pie Chart" },
  { value: "doughnut", label: "Doughnut Chart" },
  { value: "stacked_column", label: "Stacked Column" },
];

const LAYOUT_LABELS: Record<string, string> = {
  cover: "Cover Eksekutif",
  executive_dashboard: "Executive Dashboard",
  table_two_charts: "Tabel + Dual Chart",
  kpi_table_charts: "KPI + Tabel + Charts",
  kpi_summary: "KPI Summary",
  chart_insight: "Chart + Insight",
  two_charts: "Dual Chart",
  table_summary: "Data Table",
  recommendations: "Strategi & Aksi",
  closing: "Penutup",
};

const MiniChartPreview: React.FC<{ chart: ChartSpec; palette: string[]; textColor: string }> = ({
  chart,
  palette,
  textColor,
}) => {
  const values = chart.series[0]?.values || [];
  const maxVal = Math.max(...values.map((v) => Math.abs(v)), 1);
  const cats = chart.categories.slice(0, 7);
  const vals = values.slice(0, 7);

  if (chart.chart_type === "pie" || chart.chart_type === "doughnut") {
    const sum = vals.reduce((acc, v) => acc + Math.max(v, 0), 0) || 1;
    let cumulative = 0;
    const radius = 34;
    const cx = 44;
    const cy = 44;

    return (
      <div className="flex h-full items-center justify-center gap-3 px-2">
        <svg viewBox="0 0 88 88" className="h-24 w-24 shrink-0">
          {vals.map((v, i) => {
            const pct = Math.max(v, 0) / sum;
            const startAngle = cumulative * 2 * Math.PI - Math.PI / 2;
            cumulative += pct;
            const endAngle = cumulative * 2 * Math.PI - Math.PI / 2;
            const largeArc = pct > 0.5 ? 1 : 0;
            const x1 = cx + radius * Math.cos(startAngle);
            const y1 = cy + radius * Math.sin(startAngle);
            const x2 = cx + radius * Math.cos(endAngle);
            const y2 = cy + radius * Math.sin(endAngle);
            const d = `M ${cx} ${cy} L ${x1} ${y1} A ${radius} ${radius} 0 ${largeArc} 1 ${x2} ${y2} Z`;
            return <path key={i} d={d} fill={palette[i % palette.length]} />;
          })}
          {chart.chart_type === "doughnut" && <circle cx={cx} cy={cy} r={16} fill="#FFFFFF" opacity={0.92} />}
        </svg>
        <div className="space-y-1 overflow-hidden text-[9px]" style={{ color: textColor }}>
          {cats.slice(0, 4).map((c, i) => (
            <div key={i} className="flex items-center gap-1.5 truncate">
              <span
                className="inline-block h-2 w-2 shrink-0 rounded-sm"
                style={{ backgroundColor: palette[i % palette.length] }}
              />
              <span className="truncate">{c}</span>
            </div>
          ))}
        </div>
      </div>
    );
  }

  if (chart.chart_type === "line" || chart.chart_type === "area") {
    const w = 180;
    const h = 74;
    const stepX = vals.length > 1 ? (w - 20) / (vals.length - 1) : 0;
    const points = vals.map((v, i) => {
      const x = 10 + i * stepX;
      const y = h - 12 - (Math.max(v, 0) / maxVal) * (h - 24);
      return `${x},${y}`;
    });
    const areaPath = `M 10,${h - 12} L ${points.join(" L ")} L ${10 + (vals.length - 1) * stepX},${h - 12} Z`;

    return (
      <svg viewBox={`0 0 ${w} ${h}`} className="h-full w-full">
        {chart.chart_type === "area" && (
          <path d={areaPath} fill={palette[0]} opacity={0.18} />
        )}
        <polyline
          fill="none"
          stroke={palette[0]}
          strokeWidth="2.5"
          strokeLinejoin="round"
          strokeLinecap="round"
          points={points.join(" ")}
        />
        {vals.map((v, i) => {
          const x = 10 + i * stepX;
          const y = h - 12 - (Math.max(v, 0) / maxVal) * (h - 24);
          return <circle key={i} cx={x} cy={y} r="3" fill={palette[1] || palette[0]} />;
        })}
      </svg>
    );
  }

  // Column / Bar / Stacked Column
  if (chart.chart_type === "bar") {
    return (
      <div className="flex h-full flex-col justify-center gap-1.5 px-2">
        {vals.slice(0, 5).map((v, i) => (
          <div key={i} className="flex items-center gap-1.5">
            <span className="w-14 truncate text-right text-[8px] opacity-75" style={{ color: textColor }}>
              {cats[i]}
            </span>
            <div className="h-2.5 flex-1 rounded-sm bg-black/5">
              <div
                className="h-full rounded-sm"
                style={{
                  width: `${Math.max(8, (Math.abs(v) / maxVal) * 100)}%`,
                  backgroundColor: palette[i === 0 ? 0 : 1] || palette[0],
                }}
              />
            </div>
          </div>
        ))}
      </div>
    );
  }

  return (
    <div className="flex h-full items-end justify-around gap-1.5 px-2 pb-2 pt-3">
      {vals.map((v, i) => (
        <div key={i} className="flex h-full flex-1 flex-col items-center justify-end gap-1">
          <div
            className="w-full max-w-[24px] rounded-t-sm"
            style={{
              height: `${Math.max(10, (Math.abs(v) / maxVal) * 100)}%`,
              backgroundColor: palette[0],
              opacity: i === 0 ? 1 : 0.82,
            }}
          />
          <span className="w-full truncate text-center text-[7px] opacity-70" style={{ color: textColor }}>
            {cats[i]}
          </span>
        </div>
      ))}
    </div>
  );
};

export const SlidePreviewCard: React.FC<SlidePreviewCardProps> = ({
  slide,
  index,
  total,
  theme,
  accentOverride,
  onUpdate,
  onMove,
  onDelete,
}) => {
  const [editing, setEditing] = useState(false);

  const effectiveAccent = accentOverride || theme.accent;
  const palette = accentOverride
    ? [accentOverride, ...theme.chart_palette.filter((c) => c.toLowerCase() !== accentOverride.toLowerCase())]
    : theme.chart_palette;

  const handleBulletChange = (bIdx: number, val: string) => {
    const next = [...slide.bullets];
    next[bIdx] = val;
    onUpdate({ ...slide, bullets: next });
  };

  const handleChartTypeChange = (nextType: ChartType) => {
    if (!slide.chart) return;
    onUpdate({
      ...slide,
      chart: { ...slide.chart, chart_type: nextType },
    });
  };

  return (
    <article className="overflow-hidden rounded-xl border border-line bg-white">
      {/* Card Toolbar */}
      <div className="flex flex-wrap items-center justify-between gap-2 border-b border-line bg-paper/70 px-4 py-2.5">
        <div className="flex items-center gap-2.5">
          <span className="inline-flex h-6 w-6 items-center justify-center rounded bg-brand text-xs font-semibold text-white tabular-nums">
            {index + 1}
          </span>
          <span className="text-xs font-semibold text-ink">
            {LAYOUT_LABELS[slide.layout] || slide.layout}
          </span>
          {slide.chart && (
            <select
              value={slide.chart.chart_type}
              onChange={(e) => handleChartTypeChange(e.target.value as ChartType)}
              className="rounded border border-line bg-white px-2 py-0.5 text-[11px] font-medium text-ink focus:border-brand focus:outline-none"
              aria-label="Pilih tipe chart"
            >
              {CHART_TYPE_OPTIONS.map((opt) => (
                <option key={opt.value} value={opt.value}>
                  {opt.label}
                </option>
              ))}
            </select>
          )}
        </div>

        <div className="flex items-center gap-1.5">
          <button
            type="button"
            onClick={() => setEditing((v) => !v)}
            className={`rounded px-2.5 py-1 text-xs font-medium transition ${
              editing
                ? "bg-brand text-white"
                : "border border-line bg-white text-ink hover:border-brand"
            }`}
          >
            {editing ? "Selesai Edit" : "Edit Teks"}
          </button>
          <button
            type="button"
            disabled={index === 0}
            onClick={() => onMove(-1)}
            title="Pindah ke atas"
            className="rounded border border-line bg-white px-2 py-1 text-xs text-ink hover:border-brand disabled:opacity-35"
          >
            ↑
          </button>
          <button
            type="button"
            disabled={index === total - 1}
            onClick={() => onMove(1)}
            title="Pindah ke bawah"
            className="rounded border border-line bg-white px-2 py-1 text-xs text-ink hover:border-brand disabled:opacity-35"
          >
            ↓
          </button>
          <button
            type="button"
            disabled={total <= 1}
            onClick={onDelete}
            title="Hapus slide"
            className="rounded border border-line bg-white px-2 py-1 text-xs text-red-700 hover:border-red-400 disabled:opacity-35"
          >
            Hapus
          </button>
        </div>
      </div>

      {/* Visual 16:9 Slide Miniature */}
      <div className="p-4">
        <div
          className="relative aspect-[16/9] w-full overflow-hidden rounded-lg border shadow-sm"
          style={{
            backgroundColor: slide.layout === "cover" || slide.layout === "closing" ? theme.cover_bg : theme.bg,
            borderColor: theme.border,
            color: slide.layout === "cover" || slide.layout === "closing" ? theme.cover_text : theme.text,
          }}
        >
          {slide.layout === "cover" ? (
            <div className="flex h-full">
              <div className="flex flex-1 flex-col justify-center px-6 py-5">
                {slide.section_label && (
                  <span
                    className="inline-block w-fit rounded px-2 py-0.5 text-[8px] font-bold uppercase tracking-wider text-white"
                    style={{ backgroundColor: effectiveAccent }}
                  >
                    {slide.section_label}
                  </span>
                )}
                <h3 className="mt-2.5 text-xl font-bold leading-tight sm:text-2xl">
                  {slide.title}
                </h3>
                <div className="mt-2 h-1 w-12" style={{ backgroundColor: effectiveAccent }} />
                {slide.subtitle && (
                  <p className="mt-2 max-w-md text-[10px] opacity-80 sm:text-xs">{slide.subtitle}</p>
                )}
              </div>
              <div
                className="hidden w-[31%] shrink-0 border-l-4 p-3 sm:flex sm:flex-col sm:justify-center sm:gap-1.5"
                style={{
                  backgroundColor: theme.is_dark ? theme.surface : theme.primary,
                  borderColor: effectiveAccent,
                }}
              >
                {(slide.kpis || []).slice(0, 3).map((k, ki) => (
                  <div
                    key={ki}
                    className="rounded border-l-2 px-2 py-1.5"
                    style={{
                      backgroundColor: theme.cover_bg,
                      borderColor: palette[ki % palette.length],
                    }}
                  >
                    <div className="truncate text-[7px] uppercase opacity-70">{k.label}</div>
                    <div className="truncate text-[11px] font-bold tabular-nums">{k.value}</div>
                  </div>
                ))}
              </div>
            </div>
          ) : slide.layout === "closing" ? (
            <div className="flex h-full flex-col justify-between">
              <div className="h-1.5 w-full" style={{ backgroundColor: effectiveAccent }} />
              <div className="flex flex-1 flex-col items-center justify-center px-6 text-center">
                <h3 className="text-2xl font-bold tracking-wide">{slide.title}</h3>
                <div className="my-2 h-1 w-14" style={{ backgroundColor: effectiveAccent }} />
                {slide.subtitle && <p className="max-w-lg text-[10px] opacity-85">{slide.subtitle}</p>}
                {slide.kpis.length > 0 && (
                  <div className="mt-4 grid w-full max-w-lg grid-cols-3 gap-2">
                    {slide.kpis.slice(0, 3).map((k, ki) => (
                      <div
                        key={ki}
                        className="rounded border-t-2 px-2 py-2"
                        style={{
                          backgroundColor: theme.is_dark ? theme.surface : theme.primary,
                          borderColor: palette[ki % palette.length],
                        }}
                      >
                        <div className="truncate text-[10px] font-bold tabular-nums">{k.value}</div>
                        <div className="truncate text-[7px] opacity-75">{k.label}</div>
                      </div>
                    ))}
                  </div>
                )}
              </div>
              <div className="h-1.5 w-full" style={{ backgroundColor: effectiveAccent }} />
            </div>
          ) : (
            <div className="flex h-full flex-col">
              {/* Dual-tone top bar */}
              <div className="flex h-1 w-full shrink-0">
                <div className="w-[82%]" style={{ backgroundColor: theme.primary }} />
                <div className="w-[18%]" style={{ backgroundColor: effectiveAccent }} />
              </div>
              {/* White header band */}
              <div
                className="shrink-0 border-b px-4 py-2"
                style={{ backgroundColor: theme.surface, borderColor: theme.border }}
              >
                {slide.section_label && (
                  <div
                    className="text-[8px] font-bold uppercase tracking-wider"
                    style={{ color: effectiveAccent }}
                  >
                    {slide.section_label}
                  </div>
                )}
                <h3 className="truncate text-xs font-bold sm:text-sm">{slide.title}</h3>
                {slide.subtitle && (
                  <p className="truncate text-[9px]" style={{ color: theme.text_muted }}>
                    {slide.subtitle}
                  </p>
                )}
              </div>

              <div className="flex flex-1 flex-col overflow-hidden px-4 py-2.5">
                {/* Body by Layout */}
                <div className="flex-1 overflow-hidden">
                  {slide.layout === "executive_dashboard" && (
                    <div className="flex h-full flex-col gap-2">
                      {slide.kpis.length > 0 && (
                        <div className="grid grid-cols-4 gap-1.5">
                          {slide.kpis.slice(0, 4).map((k, ki) => (
                            <div
                              key={ki}
                              className="rounded border border-l-2 p-1.5"
                              style={{
                                backgroundColor: theme.surface,
                                borderColor: theme.border,
                                borderLeftColor: palette[ki % palette.length],
                              }}
                            >
                              <div className="truncate text-[7px] uppercase" style={{ color: theme.text_muted }}>
                                {k.label}
                              </div>
                              <div
                                className="truncate text-xs font-bold tabular-nums"
                                style={{ color: theme.is_dark ? theme.text : palette[ki % palette.length] }}
                              >
                                {k.value}
                              </div>
                            </div>
                          ))}
                        </div>
                      )}
                      <div className="grid flex-1 grid-cols-12 gap-2 overflow-hidden">
                        <div
                          className="col-span-7 flex flex-col rounded border p-1.5"
                          style={{ backgroundColor: theme.surface, borderColor: theme.border }}
                        >
                          {slide.chart && (
                            <>
                              <div className="truncate text-[8px] font-bold">{slide.chart.title}</div>
                              <div className="flex-1 overflow-hidden">
                                <MiniChartPreview chart={slide.chart} palette={palette} textColor={theme.text} />
                              </div>
                            </>
                          )}
                        </div>
                        <div
                          className="col-span-5 flex flex-col gap-1 overflow-hidden rounded border p-1.5"
                          style={{ backgroundColor: theme.surface, borderColor: theme.border }}
                        >
                          {slide.bullets.slice(0, 3).map((b, bi) => (
                            <div
                              key={bi}
                              className="flex items-start gap-1.5 rounded p-1 text-[8px] leading-tight"
                              style={{ backgroundColor: theme.bg }}
                            >
                              <span
                                className="shrink-0 rounded px-1 py-0.5 text-[7px] font-bold text-white"
                                style={{ backgroundColor: palette[bi % palette.length] }}
                              >
                                0{bi + 1}
                              </span>
                              <span className="line-clamp-2">{b}</span>
                            </div>
                          ))}
                        </div>
                      </div>
                    </div>
                  )}

                  {(slide.layout === "table_two_charts" || slide.layout === "kpi_table_charts") && (
                    <div className="flex h-full flex-col gap-1.5">
                      {slide.table && (
                        <div
                          className="h-[42%] overflow-hidden rounded border"
                          style={{ backgroundColor: theme.surface, borderColor: theme.border }}
                        >
                          <table className="w-full text-left text-[8px]">
                            <thead>
                              <tr style={{ backgroundColor: theme.primary, color: theme.is_dark ? "#0F172A" : "#FFFFFF" }}>
                                {slide.table.headers.slice(0, 6).map((h, hi) => (
                                  <th key={hi} className="truncate px-1.5 py-0.5 font-semibold">
                                    {h}
                                  </th>
                                ))}
                              </tr>
                            </thead>
                            <tbody>
                              {slide.table.rows.slice(0, 4).map((row, ri) => (
                                <tr key={ri} style={{ backgroundColor: ri % 2 === 0 ? theme.surface : theme.bg }}>
                                  {row.slice(0, 6).map((cell, ci) => (
                                    <td key={ci} className="truncate px-1.5 py-0.5 tabular-nums">
                                      {cell}
                                    </td>
                                  ))}
                                </tr>
                              ))}
                            </tbody>
                          </table>
                        </div>
                      )}
                      <div className="grid flex-1 grid-cols-2 gap-2 overflow-hidden">
                        {[slide.chart, slide.secondary_chart].map((c, ci) =>
                          c ? (
                            <div
                              key={ci}
                              className="flex flex-col rounded border p-1.5"
                              style={{ backgroundColor: theme.surface, borderColor: theme.border }}
                            >
                              <div className="truncate text-[8px] font-bold">{c.title}</div>
                              <div className="flex-1 overflow-hidden">
                                <MiniChartPreview chart={c} palette={palette} textColor={theme.text} />
                              </div>
                            </div>
                          ) : ci === 1 && slide.bullets.length > 0 ? (
                            <div
                              key={ci}
                              className="flex flex-col gap-1 overflow-hidden rounded border p-1.5"
                              style={{ backgroundColor: theme.surface, borderColor: theme.border }}
                            >
                              {slide.bullets.slice(0, 3).map((b, bi) => (
                                <div key={bi} className="line-clamp-2 text-[8px]">
                                  <span className="mr-1 font-bold" style={{ color: effectiveAccent }}>0{bi + 1}</span>
                                  {b}
                                </div>
                              ))}
                            </div>
                          ) : null
                        )}
                      </div>
                    </div>
                  )}

                  {slide.layout === "kpi_summary" && (
                    <div className="flex h-full flex-col gap-2">
                      <div className="grid grid-cols-2 gap-2 sm:grid-cols-4">
                        {slide.kpis.slice(0, 4).map((k, ki) => (
                          <div
                            key={ki}
                            className="rounded border p-2"
                            style={{ backgroundColor: theme.surface, borderColor: theme.border }}
                          >
                            <div className="truncate text-[9px]" style={{ color: theme.text_muted }}>
                              {k.label}
                            </div>
                            <div
                              className="mt-0.5 truncate text-sm font-bold tabular-nums"
                              style={{ color: theme.is_dark ? theme.text : theme.primary }}
                            >
                              {k.value}
                            </div>
                          </div>
                        ))}
                      </div>
                      <div
                        className="flex-1 overflow-hidden rounded border p-2.5 text-[10px]"
                        style={{ backgroundColor: theme.surface, borderColor: theme.border }}
                      >
                        <ul className="space-y-1">
                          {slide.bullets.slice(0, 3).map((b, bi) => (
                            <li key={bi} className="truncate">
                              <span className="mr-1.5 font-bold" style={{ color: effectiveAccent }}>
                                0{bi + 1}
                              </span>
                              {b}
                            </li>
                          ))}
                        </ul>
                      </div>
                    </div>
                  )}

                  {slide.layout === "chart_insight" && (
                    <div className="grid h-full grid-cols-12 gap-3">
                      <div
                        className="col-span-7 flex flex-col rounded border p-2"
                        style={{ borderColor: theme.border }}
                      >
                        {slide.chart && (
                          <>
                            <div className="truncate text-[9px] font-semibold opacity-80">
                              {slide.chart.title}
                            </div>
                            <div className="flex-1 overflow-hidden">
                              <MiniChartPreview
                                chart={slide.chart}
                                palette={palette}
                                textColor={theme.text}
                              />
                            </div>
                          </>
                        )}
                      </div>
                      <div
                        className="col-span-5 overflow-hidden rounded border p-2.5"
                        style={{ backgroundColor: theme.surface, borderColor: theme.border }}
                      >
                        <div
                          className="mb-1.5 text-[8px] font-bold uppercase tracking-wider"
                          style={{ color: effectiveAccent }}
                        >
                          Key Insights
                        </div>
                        <ul className="space-y-1.5 text-[10px] leading-snug">
                          {slide.bullets.slice(0, 4).map((b, bi) => (
                            <li key={bi} className="line-clamp-2">
                              <span className="mr-1" style={{ color: effectiveAccent }}>
                                ▪
                              </span>
                              {b}
                            </li>
                          ))}
                        </ul>
                      </div>
                    </div>
                  )}

                  {slide.layout === "two_charts" && (
                    <div className="grid h-full grid-cols-2 gap-3">
                      {[slide.chart, slide.secondary_chart].map((c, ci) => (
                        <div
                          key={ci}
                          className="flex flex-col rounded border p-2"
                          style={{ borderColor: theme.border }}
                        >
                          {c && (
                            <>
                              <div className="truncate text-[9px] font-semibold">{c.title}</div>
                              <div className="flex-1 overflow-hidden">
                                <MiniChartPreview chart={c} palette={palette} textColor={theme.text} />
                              </div>
                            </>
                          )}
                        </div>
                      ))}
                    </div>
                  )}

                  {slide.layout === "table_summary" && slide.table && (
                    <div className="h-full overflow-hidden rounded border" style={{ borderColor: theme.border }}>
                      <table className="w-full text-left text-[9px]">
                        <thead>
                          <tr style={{ backgroundColor: theme.primary, color: theme.is_dark ? "#0F172A" : "#FFFFFF" }}>
                            {slide.table.headers.slice(0, 6).map((h, hi) => (
                              <th key={hi} className="truncate px-2 py-1 font-semibold">
                                {h}
                              </th>
                            ))}
                          </tr>
                        </thead>
                        <tbody>
                          {slide.table.rows.slice(0, 6).map((row, ri) => (
                            <tr
                              key={ri}
                              style={{ backgroundColor: ri % 2 === 0 ? theme.bg : theme.surface }}
                            >
                              {row.slice(0, 6).map((cell, ci) => (
                                <td key={ci} className="truncate px-2 py-1 tabular-nums">
                                  {cell}
                                </td>
                              ))}
                            </tr>
                          ))}
                        </tbody>
                      </table>
                    </div>
                  )}

                  {slide.layout === "recommendations" && (
                    <div className="grid h-full grid-cols-3 gap-2.5">
                      {slide.bullets.slice(0, 3).map((b, bi) => (
                        <div
                          key={bi}
                          className="flex flex-col rounded border p-2.5"
                          style={{ backgroundColor: theme.surface, borderColor: theme.border }}
                        >
                          <div className="text-base font-bold" style={{ color: effectiveAccent }}>
                            0{bi + 1}
                          </div>
                          <p className="mt-1 line-clamp-5 text-[10px] leading-snug">{b}</p>
                        </div>
                      ))}
                    </div>
                  )}
                </div>
              </div>
            </div>
          )}
        </div>

        {/* Inline Editor Drawer */}
        {editing && (
          <div className="mt-4 space-y-3 rounded-lg border border-line bg-paper/70 p-4">
            <div className="grid grid-cols-1 gap-3 sm:grid-cols-2">
              <div>
                <label className="mb-1 block text-[11px] font-semibold text-muted">Judul Slide</label>
                <input
                  type="text"
                  value={slide.title}
                  onChange={(e) => onUpdate({ ...slide, title: e.target.value })}
                  className="w-full rounded-md border border-line bg-white px-2.5 py-1.5 text-xs text-ink focus:border-brand focus:outline-none"
                />
              </div>
              <div>
                <label className="mb-1 block text-[11px] font-semibold text-muted">Subjudul</label>
                <input
                  type="text"
                  value={slide.subtitle || ""}
                  onChange={(e) => onUpdate({ ...slide, subtitle: e.target.value })}
                  className="w-full rounded-md border border-line bg-white px-2.5 py-1.5 text-xs text-ink focus:border-brand focus:outline-none"
                />
              </div>
            </div>

            {slide.bullets.length > 0 && (
              <div>
                <label className="mb-1 block text-[11px] font-semibold text-muted">Poin Insight / Rekomendasi</label>
                <div className="space-y-1.5">
                  {slide.bullets.map((b, bi) => (
                    <input
                      key={bi}
                      type="text"
                      value={b}
                      onChange={(e) => handleBulletChange(bi, e.target.value)}
                      className="w-full rounded-md border border-line bg-white px-2.5 py-1.5 text-xs text-ink focus:border-brand focus:outline-none"
                    />
                  ))}
                </div>
              </div>
            )}
          </div>
        )}
      </div>
    </article>
  );
};
