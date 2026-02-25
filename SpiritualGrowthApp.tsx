\
"use client";

import React, { useEffect, useMemo, useState } from "react";
import {
  Radar,
  RadarChart,
  PolarGrid,
  PolarAngleAxis,
  PolarRadiusAxis,
  ResponsiveContainer,
  Tooltip,
  Legend,
} from "recharts";
import * as XLSX from "xlsx";

const STAGES = [
  { key: "faith", label: "믿음" },
  { key: "virtue", label: "덕" },
  { key: "knowledge", label: "지식" },
  { key: "selfControl", label: "절제" },
  { key: "perseverance", label: "인내" },
  { key: "godliness", label: "경건" },
  { key: "brotherlyLove", label: "형제사랑" },
  { key: "love", label: "사랑" },
] as const;

const QUESTIONS: Record<string, string[]> = {
  faith: [
    "미래가 불안할 때 먼저 기도한다.",
    "계획이 틀어질 때 하나님의 뜻을 신뢰하려 한다.",
    "손해가 예상되어도 말씀 기준으로 결정한다.",
    "문제가 생길 때 ‘하나님이 하실 일’을 기대하며 마음을 지킨다.",
    "내가 통제할 수 없는 영역을 하나님께 맡기는 연습을 한다.",
  ],
  virtue: [
    "아무도 모를 상황에서도 정직을 지킨다.",
    "이익보다 옳음을 선택한다.",
    "말과 행동이 신앙 고백과 일치한다.",
    "약속(시간/돈/관계)을 가볍게 여기지 않고 지키려 한다.",
    "내 실수를 인정하고 책임지는 태도가 있다.",
  ],
  knowledge: [
    "갈등 상황에서 말씀 기준을 떠올린다.",
    "성경을 정기적으로 배우고 묵상한다.",
    "내가 믿는 이유를 설명할 수 있다.",
    "무엇이 본질인지(복음/사랑/거룩)를 분별하려 한다.",
    "정보(유튜브/책)보다 성경이 최종 기준이 되도록 점검한다.",
  ],
  selfControl: [
    "화가 날 때 바로 반응하지 않고 멈춘다.",
    "소비·식욕·말을 스스로 조절한다.",
    "스마트폰·미디어 사용을 통제할 수 있다.",
    "유혹/중독적 습관을 끊기 위한 구체적 장치를 마련한다.",
    "피곤할수록 더 쉽게 무너지는 패턴을 알고 예방한다.",
  ],
  perseverance: [
    "기도 응답이 늦어도 포기하지 않는다.",
    "반복되는 문제에도 다시 시도한다.",
    "어려움 속에서도 예배/말씀/기도를 놓지 않는다.",
    "잘 안 풀려도 ‘계속’ 하려는 작은 루틴을 지킨다.",
    "비난/오해를 받아도 믿음의 길을 끝까지 가려 한다.",
  ],
  godliness: [
    "바빠도 말씀과 기도 시간을 지킨다.",
    "혼자 있을 때도 하나님을 의식한다.",
    "결정할 때 ‘하나님이 기뻐하실까’를 먼저 생각한다.",
    "작은 일(말투/태도/시간)에서도 하나님께 예배하듯 산다.",
    "감사와 회개가 삶의 리듬으로 자리 잡아 간다.",
  ],
  brotherlyLove: [
    "공동체를 위해 실제로 섬긴다.",
    "나를 힘들게 한 사람을 위해 기도한다.",
    "비판보다 격려를 더 많이 한다.",
    "연약한 지체를 판단보다 돌봄으로 대하려 한다.",
    "갈등이 생기면 피하지 않고 사랑으로 풀려고 노력한다.",
  ],
  love: [
    "대가 없이 베푼다.",
    "나를 오해한 사람을 축복하려 노력한다.",
    "감정보다 결단으로 사랑한다.",
    "상대의 유익을 위해 내 권리를 내려놓을 수 있다.",
    "원수(불편한 사람)를 위해 선을 행하려 한다.",
  ],
};

type Answers = Record<string, [number | "", number | "", number | "", number | "", number | ""]>;

type Snapshot = {
  id: string;
  label: string;
  createdAt: string;
  stageAvgs: Record<string, number>;
  overallAvg: number;
  maxV: number;
  minV: number;
  deviation: number;
  sbi: number;
};

function clampScore(v: number) {
  if (Number.isNaN(v)) return "" as const;
  return Math.max(1, Math.min(5, v));
}

function avg(nums: number[]) {
  if (!nums.length) return 0;
  return nums.reduce((a, b) => a + b, 0) / nums.length;
}

function round1(n: number) {
  return Math.round(n * 10) / 10;
}

function uid() {
  return Math.random().toString(36).slice(2) + Date.now().toString(36);
}

function getDefaultAnswers(): Answers {
  const a: Answers = {} as Answers;
  for (const s of STAGES) a[s.key] = ["", "", "", "", ""];
  return a;
}

function sbiClass(sbi: number) {
  if (sbi >= 4.2) return { label: "매우 건강한 균형", cls: "bg-emerald-50 text-emerald-800 border-emerald-200" };
  if (sbi >= 3.5) return { label: "안정적 성장", cls: "bg-emerald-50 text-emerald-700 border-emerald-200" };
  if (sbi >= 3.0) return { label: "불균형 경고", cls: "bg-amber-50 text-amber-800 border-amber-200" };
  return { label: "집중 훈련 필요", cls: "bg-rose-50 text-rose-800 border-rose-200" };
}

function warningFlags(stageAvgs: Record<string, number>) {
  const values = STAGES.map((s) => stageAvgs[s.key] ?? 0);
  const minV = Math.min(...values);
  const maxV = Math.max(...values);
  const dev = maxV - minV;

  const lowStages = STAGES
    .filter((s) => (stageAvgs[s.key] ?? 0) > 0 && (stageAvgs[s.key] ?? 0) <= 2.5)
    .map((s) => s.label);

  const specialLow: string[] = [];
  if ((stageAvgs.love ?? 0) > 0 && (stageAvgs.love ?? 0) === minV) specialLow.push("사랑");
  if ((stageAvgs.selfControl ?? 0) > 0 && (stageAvgs.selfControl ?? 0) === minV) specialLow.push("절제");

  return { dev, lowStages, specialLow };
}

function downloadBlob(blob: Blob, filename: string) {
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = filename;
  a.click();
  URL.revokeObjectURL(url);
}

function safeDate() {
  return new Date().toISOString().slice(0, 10);
}

function Card({ title, children }: { title: string; children: React.ReactNode }) {
  return (
    <div className="rounded-2xl border border-neutral-200 shadow-sm bg-white">
      <div className="px-5 py-4 border-b border-neutral-200">
        <div className="font-semibold">{title}</div>
      </div>
      <div className="p-5">{children}</div>
    </div>
  );
}

function Button({
  children,
  onClick,
  variant = "primary",
  type = "button",
}: {
  children: React.ReactNode;
  onClick?: () => void;
  variant?: "primary" | "secondary" | "outline" | "ghost";
  type?: "button" | "submit";
}) {
  const cls =
    variant === "primary"
      ? "bg-neutral-900 text-white hover:bg-neutral-800"
      : variant === "secondary"
      ? "bg-neutral-100 text-neutral-900 hover:bg-neutral-200"
      : variant === "outline"
      ? "border border-neutral-300 hover:bg-neutral-50"
      : "hover:bg-neutral-50";
  return (
    <button type={type} onClick={onClick} className={`rounded-xl px-3 py-2 text-sm transition ${cls}`}>
      {children}
    </button>
  );
}

function Input({ value, onChange, placeholder }: { value: any; onChange: (v: string) => void; placeholder?: string }) {
  return (
    <input
      inputMode="numeric"
      className="w-full rounded-xl border border-neutral-300 px-3 py-2 text-sm focus:outline-none focus:ring-2 focus:ring-neutral-300"
      value={value}
      placeholder={placeholder}
      onChange={(e) => onChange(e.target.value)}
    />
  );
}

export default function SpiritualGrowthApp() {
  const [answers, setAnswers] = useState<Answers>(() => getDefaultAnswers());
  const [snapshots, setSnapshots] = useState<Snapshot[]>([]);
  const [tab, setTab] = useState<"single" | "compare">("single");
  const [pwaOpen, setPwaOpen] = useState(false);

  useEffect(() => {
    try {
      const raw = localStorage.getItem("spiritualGrowth:v2");
      if (!raw) return;
      const parsed = JSON.parse(raw);
      if (parsed?.answers) setAnswers(() => parsed.answers);
      if (Array.isArray(parsed?.snapshots)) setSnapshots(() => parsed.snapshots);
    } catch {}
  }, []);

  useEffect(() => {
    try {
      localStorage.setItem("spiritualGrowth:v2", JSON.stringify({ answers, snapshots }));
    } catch {}
  }, [answers, snapshots]);

  const stageAvgs = useMemo(() => {
    const out: Record<string, number> = {};
    for (const s of STAGES) {
      const raw = answers[s.key];
      const nums = raw.filter((x): x is number => typeof x === "number");
      out[s.key] = nums.length ? avg(nums) : 0;
    }
    return out;
  }, [answers]);

  const computed = useMemo(() => {
    const present = STAGES.map((s) => stageAvgs[s.key]).filter((v) => v > 0);
    const overallAvg = present.length ? avg(present) : 0;

    const all = STAGES.map((s) => stageAvgs[s.key]);
    const maxV = all.length ? Math.max(...all) : 0;
    const minV = all.length ? Math.min(...all) : 0;
    const deviation = maxV - minV;
    const sbi = overallAvg ? overallAvg - deviation * 0.5 : 0;

    const radarData = STAGES.map((s) => ({ stage: s.label, score: round1(stageAvgs[s.key] || 0) }));
    return { overallAvg, maxV, minV, deviation, sbi, radarData };
  }, [stageAvgs]);

  const flags = useMemo(() => warningFlags(stageAvgs), [stageAvgs]);
  const sbiMeta = useMemo(() => sbiClass(computed.sbi), [computed.sbi]);

  const setScore = (stageKey: string, idx: 0 | 1 | 2 | 3 | 4, value: string) => {
    const n = value === "" ? "" : clampScore(Number(value));
    setAnswers((prev) => {
      const next = { ...prev };
      const row = [...next[stageKey]] as [number | "", number | "", number | "", number | "", number | ""];
      row[idx] = n as any;
      next[stageKey] = row;
      return next;
    });
  };

  const fillExample = (kind: "balanced" | "imbalanced") => {
    const balanced: Record<string, [number, number, number, number, number]> = {
      faith: [4, 4, 4, 4, 4],
      virtue: [4, 4, 3, 4, 4],
      knowledge: [4, 4, 5, 4, 4],
      selfControl: [3, 3, 3, 3, 3],
      perseverance: [3, 4, 3, 3, 3],
      godliness: [3, 3, 4, 3, 3],
      brotherlyLove: [4, 4, 4, 4, 4],
      love: [3, 4, 4, 3, 4],
    };
    const imbalanced: Record<string, [number, number, number, number, number]> = {
      faith: [5, 5, 4, 5, 4],
      virtue: [5, 4, 5, 4, 5],
      knowledge: [5, 5, 4, 5, 4],
      selfControl: [2, 2, 1, 2, 1],
      perseverance: [2, 2, 2, 2, 2],
      godliness: [2, 2, 3, 2, 2],
      brotherlyLove: [5, 4, 5, 5, 4],
      love: [2, 2, 2, 2, 2],
    };
    const src = kind === "balanced" ? balanced : imbalanced;
    const next: Answers = {} as Answers;
    for (const s of STAGES) next[s.key] = src[s.key] as any;
    setAnswers(next);
  };

  const reset = () => setAnswers(getDefaultAnswers());

  const addSnapshot = () => {
    const hasAny = STAGES.some((s) => (stageAvgs[s.key] ?? 0) > 0);
    if (!hasAny) return alert("먼저 점수를 입력해 주세요.");
    const label = prompt("스냅샷 이름(예: 2026-02 / 1차 / 3개월후)")?.trim();
    if (!label) return;
    if (label.toLowerCase() === "current") return alert("'Current'는 예약된 이름입니다.");
    if (snapshots.some((s) => s.label === label)) return alert("같은 이름의 스냅샷이 이미 있습니다.");

    const all = STAGES.map((s) => stageAvgs[s.key] ?? 0);
    const maxV = Math.max(...all);
    const minV = Math.min(...all);
    const deviation = maxV - minV;
    const present = all.filter((v) => v > 0);
    const overallAvg = present.length ? avg(present) : 0;
    const sbi = overallAvg ? overallAvg - deviation * 0.5 : 0;

    const snap: Snapshot = {
      id: uid(),
      label,
      createdAt: new Date().toISOString(),
      stageAvgs: { ...stageAvgs },
      overallAvg,
      maxV,
      minV,
      deviation,
      sbi,
    };
    setSnapshots((p) => [...p, snap]);
    setTab("compare");
  };

  const removeSnapshot = (id: string) => setSnapshots((p) => p.filter((s) => s.id !== id));
  const clearSnapshots = () => {
    if (!confirm("스냅샷을 모두 삭제할까요?")) return;
    setSnapshots([]);
  };

  const exportJson = () => {
    const payload = {
      version: 2,
      createdAt: new Date().toISOString(),
      answers,
      snapshots,
      computed: {
        stageAvgs: Object.fromEntries(STAGES.map((s) => [s.label, round1(stageAvgs[s.key] || 0)])),
        overallAvg: round1(computed.overallAvg),
        deviation: round1(computed.deviation),
        sbi: round1(computed.sbi),
      },
    };
    downloadBlob(new Blob([JSON.stringify(payload, null, 2)], { type: "application/json" }), `spiritual-growth-${safeDate()}.json`);
  };

  const importJson = async (file: File) => {
    const text = await file.text();
    const data = JSON.parse(text);
    if (!data?.answers) return;
    const next: Answers = getDefaultAnswers();
    for (const s of STAGES) {
      const row = data.answers?.[s.key];
      if (Array.isArray(row) && row.length === 5) {
        next[s.key] = row.map((x: any) => {
          if (x === "") return "";
          return clampScore(Number(x));
        }) as any;
      }
    }
    setAnswers(next);
    if (Array.isArray(data?.snapshots)) setSnapshots(data.snapshots);
  };

  const compareRadarData = useMemo(() => {
    const rows: any[] = STAGES.map((s) => ({ stage: s.label, Current: round1(stageAvgs[s.key] || 0) }));
    for (const snap of snapshots) {
      for (const r of rows) {
        const stageKey = STAGES.find((x) => x.label === r.stage)?.key as any;
        r[snap.label] = stageKey ? round1(snap.stageAvgs[stageKey] || 0) : 0;
      }
    }
    return rows;
  }, [snapshots, stageAvgs]);

  const exportXlsx = () => {
    const wsData: any[][] = [["Stage", "Q1", "Q2", "Q3", "Q4", "Q5", "Stage Avg"]];
    for (const s of STAGES) {
      const row = answers[s.key];
      wsData.push([
        s.label,
        row[0] === "" ? "" : row[0],
        row[1] === "" ? "" : row[1],
        row[2] === "" ? "" : row[2],
        row[3] === "" ? "" : row[3],
        row[4] === "" ? "" : row[4],
        null,
      ]);
    }
    wsData.push(["Overall Average", null, null, null, null, null, null]);
    wsData.push(["Max", null, null, null, null, null, null]);
    wsData.push(["Min", null, null, null, null, null, null]);
    wsData.push(["Deviation", null, null, null, null, null, null]);
    wsData.push(["Spiritual Balance Index", null, null, null, null, null, null]);

    const ws = XLSX.utils.aoa_to_sheet(wsData);

    for (let r = 2; r <= 9; r++) {
      ws[`G${r}`] = { t: "n", f: `AVERAGE(B${r}:F${r})` } as any;
    }
    ws["B11"] = { t: "n", f: "AVERAGE(G2:G9)" } as any;
    ws["B12"] = { t: "n", f: "MAX(G2:G9)" } as any;
    ws["B13"] = { t: "n", f: "MIN(G2:G9)" } as any;
    ws["B14"] = { t: "n", f: "B12-B13" } as any;
    ws["B15"] = { t: "n", f: "B11-(B14*0.5)" } as any;

    ws["!cols"] = [
      { wch: 14 },
      { wch: 6 },
      { wch: 6 },
      { wch: 6 },
      { wch: 6 },
      { wch: 6 },
      { wch: 10 },
    ];

    const compareHeader = ["Stage", "Current", ...snapshots.map((s) => s.label)];
    const compareRows: any[][] = [compareHeader];
    for (const stage of STAGES) {
      const row: any[] = [stage.label, round1(stageAvgs[stage.key] || 0)];
      for (const snap of snapshots) row.push(round1(snap.stageAvgs[stage.key] || 0));
      compareRows.push(row);
    }
    const ws2 = XLSX.utils.aoa_to_sheet(compareRows);
    ws2["!cols"] = [{ wch: 14 }, ...compareHeader.slice(1).map(() => ({ wch: 12 }))];

    const wb = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(wb, ws, "Assessment");
    XLSX.utils.book_append_sheet(wb, ws2, "CompareData");

    const out = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    downloadBlob(new Blob([out], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" }), `영적성장_자가진단_${safeDate()}.xlsx`);
  };

  return (
    <div className="min-h-screen p-4 md:p-8">
      <div className="mx-auto max-w-6xl space-y-4">
        <div className="flex flex-col gap-3 md:flex-row md:items-end md:justify-between">
          <div>
            <h1 className="text-2xl md:text-3xl font-semibold tracking-tight">영적 성장 자가진단</h1>
            <p className="text-sm text-neutral-600 mt-1">
              8단계(벧후 1:5–8) 균형 성장을 점검합니다. 목표는 최고점이 아니라 <span className="font-medium">편차를 줄이며 최저점을 올리는 것</span>입니다.
            </p>
          </div>
          <div className="flex flex-wrap gap-2">
            <Button variant="secondary" onClick={() => fillExample("balanced")}>예시(균형)</Button>
            <Button variant="secondary" onClick={() => fillExample("imbalanced")}>예시(불균형)</Button>
            <Button variant="outline" onClick={reset}>초기화</Button>
            <Button onClick={addSnapshot}>스냅샷 추가</Button>
            <Button variant="outline" onClick={exportXlsx}>엑셀 내보내기</Button>
            <Button variant="outline" onClick={exportJson}>JSON 저장</Button>
            <label className="rounded-xl px-3 py-2 text-sm border border-neutral-300 hover:bg-neutral-50 cursor-pointer">
              JSON 불러오기
              <input
                className="hidden"
                type="file"
                accept="application/json"
                onChange={(e) => {
                  const f = e.target.files?.[0];
                  if (f) importJson(f);
                  e.currentTarget.value = "";
                }}
              />
            </label>
            <Button variant="ghost" onClick={() => setPwaOpen(true)}>PWA(설치) 안내</Button>
          </div>
        </div>

        <div className="flex gap-2">
          <button onClick={() => setTab("single")} className={`rounded-xl px-3 py-2 text-sm border ${tab === "single" ? "bg-neutral-900 text-white border-neutral-900" : "border-neutral-300 hover:bg-neutral-50"}`}>개인 진단</button>
          <button onClick={() => setTab("compare")} className={`rounded-xl px-3 py-2 text-sm border ${tab === "compare" ? "bg-neutral-900 text-white border-neutral-900" : "border-neutral-300 hover:bg-neutral-50"}`}>기간 비교</button>
        </div>

        {tab === "single" ? (
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            <Card title="점수 입력">
              <div className="space-y-4">
                {STAGES.map((s) => (
                  <div key={s.key} className="rounded-2xl border border-neutral-200 p-4">
                    <div className="flex items-center justify-between gap-3">
                      <div className="font-medium">{s.label}</div>
                      <div className="text-sm text-neutral-600">
                        단계 평균: <span className="font-semibold">{stageAvgs[s.key] ? round1(stageAvgs[s.key]) : "-"}</span>
                      </div>
                    </div>
                    <div className="mt-3 grid gap-3">
                      {QUESTIONS[s.key].map((q, idx) => (
                        <div key={idx} className="grid grid-cols-1 md:grid-cols-[1fr_120px] items-center gap-2">
                          <div className="text-sm leading-relaxed">{idx + 1}. {q}</div>
                          <Input
                            placeholder="1~5"
                            value={answers[s.key][idx as 0 | 1 | 2 | 3 | 4] as any}
                            onChange={(v) => setScore(s.key, idx as 0 | 1 | 2 | 3 | 4, v)}
                          />
                        </div>
                      ))}
                    </div>
                  </div>
                ))}
              </div>
            </Card>

            <div className="space-y-4">
              <Card title="요약 지표">
                <div className="grid grid-cols-2 gap-3">
                  <div className="rounded-2xl border border-neutral-200 p-4">
                    <div className="text-xs text-neutral-600">전체 평균</div>
                    <div className="text-2xl font-semibold mt-1">{computed.overallAvg ? round1(computed.overallAvg) : "-"}</div>
                  </div>
                  <div className="rounded-2xl border border-neutral-200 p-4">
                    <div className="text-xs text-neutral-600">편차(최고-최저)</div>
                    <div className="text-2xl font-semibold mt-1">{computed.deviation ? round1(computed.deviation) : "-"}</div>
                  </div>
                  <div className="rounded-2xl border border-neutral-200 p-4">
                    <div className="text-xs text-neutral-600">균형지수(SBI)</div>
                    <div className="text-2xl font-semibold mt-1">{computed.sbi ? round1(computed.sbi) : "-"}</div>
                    {computed.sbi ? (
                      <div className={`inline-flex mt-2 px-2.5 py-1 text-xs rounded-full border ${sbiMeta.cls}`}>{sbiMeta.label}</div>
                    ) : null}
                  </div>
                  <div className="rounded-2xl border border-neutral-200 p-4">
                    <div className="text-xs text-neutral-600">주의 신호</div>
                    <div className="text-sm mt-1 space-y-1">
                      {flags.lowStages.length > 0 ? <div className="text-rose-700">2.5 이하: {flags.lowStages.join(", ")}</div> : <div className="text-neutral-500">-</div>}
                      {flags.dev >= 1.5 ? <div className="text-rose-700">편차 큼(≥1.5): {round1(flags.dev)}</div> : null}
                      {flags.specialLow.length > 0 ? <div className="text-rose-700">최저점 핵심축: {flags.specialLow.join(", ")}</div> : null}
                    </div>
                  </div>
                </div>
                <p className="text-sm text-neutral-600 mt-4">
                  평균이 높아도 최저점과 편차가 크면 실제 삶에서 흔들릴 수 있습니다. 가장 낮은 1~2개 축을 먼저 보강하세요.
                </p>
              </Card>

              <Card title="방사형 그래프">
                <div className="h-[420px] w-full">
                  <ResponsiveContainer width="100%" height="100%">
                    <RadarChart data={computed.radarData} margin={{ top: 16, right: 24, bottom: 16, left: 24 }}>
                      <PolarGrid />
                      <PolarAngleAxis dataKey="stage" tick={{ fontSize: 12 }} />
                      <PolarRadiusAxis angle={30} domain={[0, 5]} tickCount={6} />
                      <Tooltip formatter={(value: any) => [value, "점수"]} />
                      <Radar dataKey="score" name="Current" fillOpacity={0.2} />
                    </RadarChart>
                  </ResponsiveContainer>
                </div>
                <div className="mt-3 text-sm text-neutral-600">둥글수록 균형, 한쪽이 움푹 들어가면 그 영역이 취약합니다.</div>
              </Card>
            </div>
          </div>
        ) : (
          <div className="grid grid-cols-1 lg:grid-cols-2 gap-4">
            <Card title="스냅샷 목록">
              {snapshots.length === 0 ? (
                <p className="text-sm text-neutral-600">아직 스냅샷이 없습니다. 상단의 ‘스냅샷 추가’를 눌러 저장하세요.</p>
              ) : (
                <div className="space-y-3">
                  {snapshots.map((s) => (
                    <div key={s.id} className="rounded-2xl border border-neutral-200 p-4">
                      <div className="flex items-start justify-between gap-3">
                        <div>
                          <div className="font-semibold">{s.label}</div>
                          <div className="text-xs text-neutral-600 mt-1">{new Date(s.createdAt).toLocaleString()}</div>
                        </div>
                        <Button variant="outline" onClick={() => removeSnapshot(s.id)}>삭제</Button>
                      </div>
                      <div className="mt-3 grid grid-cols-2 gap-2 text-sm">
                        <div className="rounded-xl border border-neutral-200 p-3">
                          <div className="text-xs text-neutral-600">전체 평균</div>
                          <div className="font-semibold">{round1(s.overallAvg)}</div>
                        </div>
                        <div className="rounded-xl border border-neutral-200 p-3">
                          <div className="text-xs text-neutral-600">SBI</div>
                          <div className="font-semibold">{round1(s.sbi)}</div>
                        </div>
                      </div>
                    </div>
                  ))}
                  <div className="flex gap-2">
                    <Button variant="outline" onClick={clearSnapshots}>전체 삭제</Button>
                    <Button variant="outline" onClick={exportXlsx}>비교 포함 엑셀 내보내기</Button>
                  </div>
                </div>
              )}
            </Card>

            <Card title="기간 비교 그래프(겹쳐보기)">
              <div className="h-[460px] w-full">
                <ResponsiveContainer width="100%" height="100%">
                  <RadarChart data={compareRadarData} margin={{ top: 16, right: 24, bottom: 16, left: 24 }}>
                    <PolarGrid />
                    <PolarAngleAxis dataKey="stage" tick={{ fontSize: 12 }} />
                    <PolarRadiusAxis angle={30} domain={[0, 5]} tickCount={6} />
                    <Tooltip formatter={(value: any, name: any) => [value, name]} />
                    <Legend />
                    <Radar dataKey="Current" name="Current" fillOpacity={0.12} />
                    {snapshots.map((s) => (
                      <Radar key={s.id} dataKey={s.label} name={s.label} fillOpacity={0.08} />
                    ))}
                  </RadarChart>
                </ResponsiveContainer>
              </div>
              <div className="mt-3 text-sm text-neutral-600">‘움푹 들어간 축’이 시간이 지나며 올라오면 건강한 성장입니다. (평균↑, 최저점↑, 편차↓)</div>
            </Card>
          </div>
        )}

        {pwaOpen ? (
          <div className="fixed inset-0 z-50 bg-black/40 flex items-center justify-center p-4" onClick={() => setPwaOpen(false)}>
            <div className="w-full max-w-3xl rounded-2xl bg-white border border-neutral-200 shadow-lg" onClick={(e) => e.stopPropagation()}>
              <div className="p-5 border-b border-neutral-200 flex items-center justify-between">
                <div className="font-semibold">PWA(앱처럼 설치) 안내</div>
                <button className="text-sm text-neutral-600 hover:text-neutral-900" onClick={() => setPwaOpen(false)}>닫기</button>
              </div>
              <div className="p-5 space-y-3 text-sm">
                <div className="rounded-xl border border-neutral-200 p-4">
                  <div className="font-medium">설치 조건</div>
                  <ul className="list-disc pl-5 text-neutral-700 mt-2 space-y-1">
                    <li>HTTPS 배포(예: Vercel)</li>
                    <li><code className="px-1 py-0.5 rounded bg-neutral-100">public/manifest.json</code> 존재</li>
                    <li><code className="px-1 py-0.5 rounded bg-neutral-100">public/icon-192.png</code>, <code className="px-1 py-0.5 rounded bg-neutral-100">public/icon-512.png</code> 존재</li>
                  </ul>
                </div>
                <div className="rounded-xl border border-neutral-200 p-4">
                  <div className="font-medium">사용자 설치</div>
                  <ul className="list-disc pl-5 text-neutral-700 mt-2 space-y-1">
                    <li>안드로이드(크롬): 메뉴(⋮) → “홈 화면에 추가”</li>
                    <li>아이폰(사파리): 공유 버튼 → “홈 화면에 추가”</li>
                  </ul>
                </div>
                <div className="rounded-xl border border-neutral-200 p-4">
                  <div className="font-medium">개발 중에는 캐시가 혼란스러울 수 있어요</div>
                  <p className="text-neutral-700 mt-2">이 프로젝트는 개발 모드에서 PWA를 비활성화합니다. (배포 후 설치 동작을 확인하는 게 가장 깔끔합니다.)</p>
                </div>
              </div>
            </div>
          </div>
        ) : null}
      </div>
    </div>
  );
}
