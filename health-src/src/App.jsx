/**
 * NAITE 건강차트 — health-manager.jsx  (단일 파일 React 컴포넌트)
 *
 * 실행 환경: 일반 웹(GitHub Pages, PWA). Vite로 빌드 (React + Tailwind + lucide-react + xlsx)
 * 저장소:   이 기기 브라우저 localStorage["health-data"] (JSON, 아티팩트 때와 같은 구조)
 * 데이터:   { exercise, diet, sleep, checkups, inbody, hospital, insurance }  (각 배열, 항목마다 id)
 * 탭(8개):  대시보드 / 운동 / 식단 / 수면 / 인바디 / 건강검진 / 병원 진료 / 보장성보험
 *
 * 주의: Tailwind 대괄호 클래스(sm:w-[168px], text-[10px] 등)는 컴파일되지 않음 → 인라인 style 또는 FONT_IMPORT 안의 CSS 사용.
 * 자세한 내용은 인수인계_지침.md 참고.
 */
import React, { useState, useEffect, useMemo, useRef } from "react";
import * as XLSX from "xlsx";
import {
  Activity, Utensils, Stethoscope, ShieldCheck, LayoutDashboard,
  Plus, Trash2, ChevronRight, Loader2, HeartPulse, Download, Upload, Moon, Scale, HelpCircle
} from "lucide-react";

/* ---------- design tokens ---------- */
const C = {
  bg: "#EEF2EF",
  paper: "#FFFFFF",
  line: "#DCE3DE",
  ink: "#16221D",
  inkSoft: "#5C6F66",
  teal: "#21625A",
  tealSoft: "#DCEAE7",
  alert: "#B8442F",
  alertSoft: "#F5E1DC",
  brass: "#A9793B",
  brassSoft: "#F1E5D2",
};

const FONT_IMPORT = `
@import url('https://fonts.googleapis.com/css2?family=Gowun+Batang:wght@400;700&family=Noto+Sans+KR:wght@400;500;700&family=IBM+Plex+Mono:wght@400;500&display=swap');
.nm-sidebar { width: 100%; }
@media (min-width: 640px) { .nm-sidebar { width: 168px; flex-shrink: 0; } }
`;

const STORAGE_KEY = "health-data";

/* ---------- 기기 저장 (아티팩트 window.storage 대신) ---------- */
const store = {
  get() {
    const v = localStorage.getItem(STORAGE_KEY);
    return v ? JSON.parse(v) : null;
  },
  set(obj) {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(obj));
    return true;
  },
};

const emptyData = () => ({
  exercise: [],
  diet: [],
  sleep: [],
  checkups: [],
  inbody: [],
  hospital: [],
  insurance: [],
});

const uid = () => Math.random().toString(36).slice(2, 10);
const todayStr = () => new Date().toISOString().slice(0, 10);

function sleepHours(bedTime, wakeTime) {
  if (!bedTime || !wakeTime) return "";
  const [bh, bm] = bedTime.split(":").map(Number);
  const [wh, wm] = wakeTime.split(":").map(Number);
  let mins = (wh * 60 + wm) - (bh * 60 + bm);
  if (mins <= 0) mins += 24 * 60;
  return Math.round((mins / 60) * 10) / 10;
}

/* ---------- excel export ---------- */

const SHEET_MAPS = {
  운동기록: { key: "exercise", fields: { date: "날짜", type: "종류", duration: "시간(분)", calories: "칼로리(kcal)", steps: "걸음수", note: "메모" } },
  식단기록: { key: "diet", fields: { date: "날짜", meal: "끼니", food: "음식", calories: "칼로리(kcal)", note: "메모" } },
  수면기록: { key: "sleep", fields: { date: "날짜", bedTime: "취침시간", wakeTime: "기상시간", duration: "수면시간(h)", quality: "수면의 질", note: "메모" } },
  건강검진: { key: "checkups", fields: { date: "검진일", hospital: "검진기관", bp: "혈압", glucose: "공복혈당", cholesterol: "콜레스테롤", liver: "간수치", kidney: "신장수치", note: "종합소견" } },
  인바디: { key: "inbody", fields: { date: "측정일", place: "측정장소", weight: "체중(kg)", bodyFat: "체지방률(%)", muscleMass: "골격근량(kg)", bmi: "BMI", waist: "허리둘레(cm)", note: "메모" } },
  병원진료: { key: "hospital", fields: { hospitalName: "병원명", department: "진료과", cycleMonths: "진료주기(개월)", lastVisit: "최근방문일", nextVisit: "다음방문예정일", memo: "메모" } },
  보장성보험: { key: "insurance", fields: { company: "보험사", productName: "상품명", type: "보험종류", premium: "월납입액(원)", paymentDay: "납입일", renewalDate: "다음갱신일", coverage: "보장내용" } },
};

function toRows(arr, fields) {
  if (!arr || arr.length === 0) return [Object.fromEntries(Object.values(fields).map((h) => [h, ""]))];
  return arr.map((item) => {
    const row = {};
    Object.entries(fields).forEach(([k, label]) => { row[label] = item[k] ?? ""; });
    return row;
  });
}

function exportToExcel(data) {
  const wb = XLSX.utils.book_new();
  Object.entries(SHEET_MAPS).forEach(([sheetName, { key, fields }]) => {
    const rows = toRows(data[key], fields);
    const ws = XLSX.utils.json_to_sheet(rows);
    XLSX.utils.book_append_sheet(wb, ws, sheetName);
  });
  const stamp = todayStr().replace(/-/g, "");
  const out = XLSX.write(wb, { bookType: "xlsx", type: "array" });
  const blob = new Blob([out], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
  const url = URL.createObjectURL(blob);
  const a = document.createElement("a");
  a.href = url;
  a.download = `건강기록_${stamp}.xlsx`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

/* ---------- excel import (내보내기 형식 그대로) ---------- */

function cellText(v) {
  if (v === null || v === undefined) return "";
  if (v instanceof Date) {
    const d = new Date(v.getTime() - v.getTimezoneOffset() * 60000);
    return d.toISOString().slice(0, 10);
  }
  return String(v).trim();
}

async function readExcel(file) {
  const buf = await file.arrayBuffer();
  const wb = XLSX.read(buf, { type: "array", cellDates: true });
  const out = emptyData();
  let sheetsFound = 0;
  Object.entries(SHEET_MAPS).forEach(([sheetName, { key, fields }]) => {
    const ws = wb.Sheets[sheetName];
    if (!ws) return;
    sheetsFound++;
    const rows = XLSX.utils.sheet_to_json(ws, { defval: "", raw: true });
    rows.forEach((row) => {
      const item = {};
      let filled = false;
      Object.entries(fields).forEach(([k, label]) => {
        let v = cellText(row[label]);
        if (v !== "") filled = true;
        if (key === "sleep" && k === "duration" && v !== "" && !isNaN(Number(v))) v = Number(v);
        item[k] = v;
      });
      if (filled) out[key].push(item);
    });
  });
  if (sheetsFound === 0) throw new Error("no-sheet");
  return out;
}

const sig = (key, item) => JSON.stringify(Object.keys(Object.values(SHEET_MAPS).find((m) => m.key === key).fields).map((k) => String(item[k] ?? "")));

function mergeData(cur, inc) {
  const next = { ...cur };
  let added = 0;
  Object.keys(emptyData()).forEach((key) => {
    const seen = new Set((cur[key] || []).map((x) => sig(key, x)));
    const fresh = [];
    (inc[key] || []).forEach((x) => {
      const s = sig(key, x);
      if (seen.has(s)) return;
      seen.add(s);
      fresh.push({ id: uid(), ...x });
    });
    added += fresh.length;
    next[key] = [...(cur[key] || []), ...fresh];
  });
  return { next, added };
}

function dday(dateStr) {
  if (!dateStr) return null;
  const today = new Date(todayStr());
  const target = new Date(dateStr);
  const diff = Math.round((target - today) / 86400000);
  return diff;
}

function ddayLabel(diff) {
  if (diff === null) return "—";
  if (diff === 0) return "D-DAY";
  if (diff > 0) return `D-${diff}`;
  return `D+${Math.abs(diff)}`;
}

/* ---------- generic pieces ---------- */

function Pulse() {
  return (
    <svg viewBox="0 0 400 40" className="w-full h-8" preserveAspectRatio="none">
      <polyline
        points="0,20 60,20 80,20 95,4 110,36 125,20 145,20 160,20 175,10 190,30 205,20 400,20"
        fill="none"
        stroke={C.teal}
        strokeWidth="2"
        strokeLinejoin="round"
        strokeLinecap="round"
      />
    </svg>
  );
}

function TabButton({ active, onClick, icon: Icon, label, index }) {
  return (
    <button
      onClick={onClick}
      className="flex items-center gap-2 px-3 py-2 sm:py-3 sm:px-4 rounded-md sm:rounded-l-md sm:rounded-r-none relative transition-colors shrink-0 whitespace-nowrap"
      style={{
        background: active ? C.paper : "transparent",
        color: active ? C.ink : C.inkSoft,
      }}
    >
      <span
        className="hidden sm:inline tracking-widest"
        style={{ fontFamily: "'IBM Plex Mono', monospace", color: active ? C.teal : C.inkSoft, fontSize: 10 }}
      >
        {index}
      </span>
      <Icon size={17} strokeWidth={1.8} />
      <span className="text-xs sm:text-sm" style={{ fontFamily: "'Noto Sans KR', sans-serif", fontWeight: active ? 700 : 500 }}>
        {label}
      </span>
      {active && (
        <span
          className="hidden sm:block absolute right-0 top-0 bottom-0"
          style={{ background: C.teal, width: 3 }}
        />
      )}
      {active && (
        <span
          className="sm:hidden absolute left-0 right-0 bottom-0"
          style={{ background: C.teal, height: 2 }}
        />
      )}
    </button>
  );
}

function Field({ label, children }) {
  return (
    <label className="flex flex-col gap-1 text-xs" style={{ color: C.inkSoft, fontFamily: "'Noto Sans KR', sans-serif" }}>
      <span>{label}</span>
      {children}
    </label>
  );
}

const inputCls = "px-2.5 py-1.5 rounded border text-sm outline-none focus:ring-1";
const inputStyle = { borderColor: C.line, background: "#FCFDFC", fontFamily: "'Noto Sans KR', sans-serif" };

function Card({ children, style }) {
  return (
    <div
      className="rounded-lg border p-4"
      style={{ borderColor: C.line, background: C.paper, ...style }}
    >
      {children}
    </div>
  );
}

function RowItem({ children, onDelete }) {
  return (
    <div
      className="flex items-center justify-between gap-3 py-2.5 px-3 rounded-md"
      style={{ borderBottom: `1px solid ${C.line}` }}
    >
      <div className="flex-1 min-w-0">{children}</div>
      <button onClick={onDelete} className="opacity-40 hover:opacity-100 transition-opacity shrink-0">
        <Trash2 size={15} color={C.alert} />
      </button>
    </div>
  );
}

function SectionHeader({ title, sub }) {
  return (
    <div className="mb-4">
      <h2 style={{ fontFamily: "'Gowun Batang', serif", fontSize: 22, color: C.ink }}>{title}</h2>
      {sub && <p className="text-xs mt-0.5" style={{ color: C.inkSoft, fontFamily: "'Noto Sans KR', sans-serif" }}>{sub}</p>}
    </div>
  );
}

function EmptyState({ text }) {
  return (
    <div className="text-center py-10 text-sm" style={{ color: C.inkSoft, fontFamily: "'Noto Sans KR', sans-serif" }}>
      {text}
    </div>
  );
}

/* ---------- main app ---------- */

export default function HealthManager() {
  const [loading, setLoading] = useState(true);
  const [data, setData] = useState(emptyData());
  const [tab, setTab] = useState("dashboard");
  const [saveErr, setSaveErr] = useState(false);
  const [notice, setNotice] = useState(null);
  const [showHelp, setShowHelp] = useState(false);
  const fileRef = useRef(null);

  useEffect(() => {
    try {
      const parsed = store.get();
      if (parsed) setData({ ...emptyData(), ...parsed });
    } catch (e) {
      // 저장된 기록 없음 — 빈 상태로 시작
    } finally {
      setLoading(false);
    }
    // 브라우저가 저장 공간을 임의로 지우지 않게 요청
    if (navigator.storage && navigator.storage.persist) navigator.storage.persist().catch(() => {});
  }, []);

  const persist = (next) => {
    setData(next);
    try {
      setSaveErr(!store.set(next));
    } catch {
      setSaveErr(true);
    }
  };

  const onImport = async (e) => {
    const file = e.target.files && e.target.files[0];
    e.target.value = "";
    if (!file) return;
    try {
      const inc = await readExcel(file);
      const { next, added } = mergeData(data, inc);
      persist(next);
      setNotice({ ok: true, text: added ? `${added}건을 가져왔어요.` : "새로 추가할 기록이 없어요 (이미 다 있어요)." });
    } catch {
      setNotice({ ok: false, text: "가져오지 못했어요. 이 앱(또는 예전 앱)에서 내보낸 엑셀 파일인지 확인해 주세요." });
    }
  };

  const addItem = (key, item) => persist({ ...data, [key]: [{ id: uid(), ...item }, ...data[key]] });
  const removeItem = (key, id) => persist({ ...data, [key]: data[key].filter((x) => x.id !== id) });

  const nextHospital = useMemo(() => {
    return [...data.hospital]
      .filter((h) => h.nextVisit)
      .sort((a, b) => new Date(a.nextVisit) - new Date(b.nextVisit))[0];
  }, [data.hospital]);

  const nextInsurance = useMemo(() => {
    return [...data.insurance]
      .filter((i) => i.renewalDate)
      .sort((a, b) => new Date(a.renewalDate) - new Date(b.renewalDate))[0];
  }, [data.insurance]);

  const weekExercise = useMemo(() => {
    const cutoff = Date.now() - 7 * 86400000;
    return data.exercise.filter((e) => new Date(e.date).getTime() >= cutoff);
  }, [data.exercise]);

  const weekSleep = useMemo(() => {
    const cutoff = Date.now() - 7 * 86400000;
    return data.sleep.filter((s) => new Date(s.date).getTime() >= cutoff);
  }, [data.sleep]);

  const nav = [
    { key: "dashboard", label: "대시보드", icon: LayoutDashboard },
    { key: "exercise", label: "운동 기록", icon: Activity },
    { key: "diet", label: "식단 기록", icon: Utensils },
    { key: "sleep", label: "수면 기록", icon: Moon },
    { key: "inbody", label: "인바디", icon: Scale },
    { key: "checkup", label: "건강검진", icon: Stethoscope },
    { key: "hospital", label: "병원 진료", icon: HeartPulse },
    { key: "insurance", label: "보장성보험", icon: ShieldCheck },
  ];

  if (loading) {
    return (
      <div className="w-full flex items-center justify-center" style={{ background: C.bg, height: 600 }}>
        <Loader2 className="animate-spin" color={C.teal} />
      </div>
    );
  }

  return (
    <div className="w-full flex flex-col sm:flex-row" style={{ background: C.bg, minHeight: "100vh" }}>
      <style>{FONT_IMPORT}</style>

      {/* sidebar */}
      <div className="nm-sidebar shrink-0 flex flex-col sm:pt-6 pt-3">
        <div className="px-4 pb-3 sm:pb-5 flex sm:block items-baseline gap-2">
          <div style={{ fontFamily: "'Gowun Batang', serif", fontSize: 18, color: C.ink }}>NAITE 건강차트</div>
          <div className="sm:mt-0.5" style={{ color: C.inkSoft, fontFamily: "'IBM Plex Mono', monospace", fontSize: 11 }}>
            {todayStr()}
          </div>
        </div>

        <div className="flex sm:flex-col flex-row gap-1 overflow-x-auto sm:overflow-visible px-2 sm:px-0 pb-1 sm:pb-0">
          {nav.map((n, i) => (
            <TabButton
              key={n.key}
              active={tab === n.key}
              onClick={() => setTab(n.key)}
              icon={n.icon}
              label={n.label}
              index={String(i + 1).padStart(2, "0")}
            />
          ))}
        </div>

        <button
          onClick={() => exportToExcel(data)}
          className="mt-2 sm:mt-4 mx-2 sm:mx-3 flex items-center justify-center gap-1.5 text-xs px-2.5 py-2 rounded-md border shrink-0"
          style={{ borderColor: C.line, color: C.teal, fontFamily: "'Noto Sans KR', sans-serif" }}
        >
          <Download size={13} /> 엑셀로 내보내기
        </button>
        <button
          onClick={() => fileRef.current && fileRef.current.click()}
          className="mt-1.5 mx-2 sm:mx-3 flex items-center justify-center gap-1.5 text-xs px-2.5 py-2 rounded-md border shrink-0"
          style={{ borderColor: C.line, color: C.teal, fontFamily: "'Noto Sans KR', sans-serif" }}
        >
          <Upload size={13} /> 엑셀 가져오기
        </button>
        <input ref={fileRef} type="file" accept=".xlsx,.xls,application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" onChange={onImport} style={{ display: "none" }} />
        <button
          onClick={() => setShowHelp(!showHelp)}
          className="mt-1.5 mx-2 sm:mx-3 flex items-center justify-center gap-1 text-xs px-2 py-1 shrink-0"
          style={{ color: C.inkSoft, fontFamily: "'Noto Sans KR', sans-serif" }}
        >
          <HelpCircle size={12} /> 기록 옮기기·백업 안내
        </button>
        {showHelp && (
          <div className="mt-1 mx-2 sm:mx-3 px-3 py-2 rounded text-xs" style={{ background: C.tealSoft, color: C.ink, lineHeight: 1.6, fontFamily: "'Noto Sans KR', sans-serif" }}>
            <b>예전 앱 기록 옮기기</b><br />
            1. 예전 건강차트(Claude 링크)에서 「엑셀로 내보내기」<br />
            2. 여기서 「엑셀 가져오기」로 그 파일 선택<br />
            같은 기록은 두 번 들어가지 않아요.<br /><br />
            <b>보관</b><br />
            기록은 이 기기(이 브라우저)에만 저장돼요. 폰과 PC는 서로 따로이니, 옮길 때도 엑셀로 내보내고 가져오세요. 가끔 내보내서 구글 드라이브에 올려 두면 안전해요.
          </div>
        )}
        {notice && (
          <div
            onClick={() => setNotice(null)}
            className="mt-2 mx-2 sm:mx-3 px-2 py-2 rounded"
            style={{ background: notice.ok ? C.tealSoft : C.alertSoft, color: notice.ok ? C.teal : C.alert, fontSize: 12, cursor: "pointer" }}
          >
            {notice.text}
          </div>
        )}

        {saveErr && (
          <div className="mt-2 sm:mt-4 mx-2 sm:mx-3 px-2 py-2 rounded" style={{ background: C.alertSoft, color: C.alert, fontSize: 11 }}>
            저장에 실패했어요. 브라우저 저장 공간을 확인해주세요.
          </div>
        )}
      </div>

      {/* main */}
      <div className="flex-1 p-4 sm:p-6 rounded-2xl sm:rounded-l-2xl sm:rounded-tr-none" style={{ background: C.paper, minHeight: "100vh" }}>
        {tab === "dashboard" && (
          <Dashboard data={data} nextHospital={nextHospital} nextInsurance={nextInsurance} weekExercise={weekExercise} weekSleep={weekSleep} />
        )}
        {tab === "exercise" && <ExerciseTab data={data.exercise} onAdd={(i) => addItem("exercise", i)} onRemove={(id) => removeItem("exercise", id)} />}
        {tab === "diet" && <DietTab data={data.diet} onAdd={(i) => addItem("diet", i)} onRemove={(id) => removeItem("diet", id)} />}
        {tab === "sleep" && <SleepTab data={data.sleep} onAdd={(i) => addItem("sleep", i)} onRemove={(id) => removeItem("sleep", id)} />}
        {tab === "inbody" && <InBodyTab data={data.inbody} onAdd={(i) => addItem("inbody", i)} onRemove={(id) => removeItem("inbody", id)} />}
        {tab === "checkup" && <CheckupTab data={data.checkups} onAdd={(i) => addItem("checkups", i)} onRemove={(id) => removeItem("checkups", id)} />}
        {tab === "hospital" && (
          <HospitalTab
            data={data.hospital}
            onAdd={(i) => addItem("hospital", i)}
            onRemove={(id) => removeItem("hospital", id)}
          />
        )}
        {tab === "insurance" && (
          <InsuranceTab
            data={data.insurance}
            onAdd={(i) => addItem("insurance", i)}
            onRemove={(id) => removeItem("insurance", id)}
          />
        )}
      </div>
    </div>
  );
}

/* ---------- dashboard ---------- */

function Dashboard({ data, nextHospital, nextInsurance, weekExercise, weekSleep }) {
  const totalMin = weekExercise.reduce((s, e) => s + Number(e.duration || 0), 0);
  const totalKcal = weekExercise.reduce((s, e) => s + Number(e.calories || 0), 0);
  const lastCheckup = data.checkups[0];
  const avgSleep = weekSleep.length
    ? Math.round((weekSleep.reduce((s, x) => s + Number(x.duration || 0), 0) / weekSleep.length) * 10) / 10
    : null;

  return (
    <div>
      <SectionHeader title="이번 주 바이탈" sub="최근 기록을 한눈에 확인해요" />
      <Pulse />

      <div className="grid grid-cols-1 sm:grid-cols-2 gap-3 mt-5">
        <Card>
          <div className="flex items-center gap-2 mb-2">
            <Activity size={16} color={C.teal} />
            <span className="text-xs" style={{ color: C.inkSoft }}>최근 7일 운동</span>
          </div>
          <div style={{ fontFamily: "'Gowun Batang', serif", fontSize: 26, color: C.ink }}>
            {weekExercise.length}<span className="text-sm ml-1" style={{ color: C.inkSoft }}>회</span>
          </div>
          <div className="text-xs mt-1" style={{ color: C.inkSoft, fontFamily: "'IBM Plex Mono', monospace" }}>
            {totalMin}분 · {totalKcal}kcal
          </div>
        </Card>

        <Card>
          <div className="flex items-center gap-2 mb-2">
            <Moon size={16} color={C.teal} />
            <span className="text-xs" style={{ color: C.inkSoft }}>최근 7일 평균 수면</span>
          </div>
          {avgSleep !== null ? (
            <>
              <div style={{ fontFamily: "'Gowun Batang', serif", fontSize: 26, color: C.ink }}>
                {avgSleep}<span className="text-sm ml-1" style={{ color: C.inkSoft }}>시간</span>
              </div>
              <div className="text-xs mt-1" style={{ color: C.inkSoft, fontFamily: "'IBM Plex Mono', monospace" }}>
                최근 {weekSleep.length}일 기록
              </div>
            </>
          ) : (
            <EmptyState text="수면 기록을 추가해보세요" />
          )}
        </Card>

        <Card>
          <div className="flex items-center gap-2 mb-2">
            <Stethoscope size={16} color={C.teal} />
            <span className="text-xs" style={{ color: C.inkSoft }}>최근 건강검진</span>
          </div>
          <div style={{ fontFamily: "'Gowun Batang', serif", fontSize: 18, color: C.ink }}>
            {lastCheckup ? lastCheckup.date : "기록 없음"}
          </div>
          <div className="text-xs mt-1" style={{ color: C.inkSoft }}>{lastCheckup?.hospital || "검진 기록을 추가해보세요"}</div>
        </Card>

        <Card style={{ borderColor: nextHospital && dday(nextHospital.nextVisit) <= 7 ? C.alert : C.line }}>
          <div className="flex items-center gap-2 mb-2">
            <HeartPulse size={16} color={C.alert} />
            <span className="text-xs" style={{ color: C.inkSoft }}>다음 병원 진료</span>
          </div>
          {nextHospital ? (
            <>
              <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 22, color: C.alert }}>
                {ddayLabel(dday(nextHospital.nextVisit))}
              </div>
              <div className="text-xs mt-1" style={{ color: C.inkSoft }}>
                {nextHospital.hospitalName} · {nextHospital.nextVisit}
              </div>
            </>
          ) : (
            <EmptyState text="예정된 진료가 없어요" />
          )}
        </Card>

        <Card style={{ borderColor: nextInsurance && dday(nextInsurance.renewalDate) <= 14 ? C.brass : C.line }}>
          <div className="flex items-center gap-2 mb-2">
            <ShieldCheck size={16} color={C.brass} />
            <span className="text-xs" style={{ color: C.inkSoft }}>다음 보험 갱신·납입</span>
          </div>
          {nextInsurance ? (
            <>
              <div style={{ fontFamily: "'IBM Plex Mono', monospace", fontSize: 22, color: C.brass }}>
                {ddayLabel(dday(nextInsurance.renewalDate))}
              </div>
              <div className="text-xs mt-1" style={{ color: C.inkSoft }}>
                {nextInsurance.company} · {nextInsurance.productName}
              </div>
            </>
          ) : (
            <EmptyState text="등록된 보험이 없어요" />
          )}
        </Card>
      </div>
    </div>
  );
}

/* ---------- exercise ---------- */

function ExerciseTab({ data, onAdd, onRemove }) {
  const [form, setForm] = useState({ date: todayStr(), type: "", duration: "", calories: "", steps: "", note: "" });
  const set = (k) => (e) => setForm({ ...form, [k]: e.target.value });

  const submit = () => {
    if (!form.type) return;
    onAdd(form);
    setForm({ date: todayStr(), type: "", duration: "", calories: "", steps: "", note: "" });
  };

  return (
    <div>
      <SectionHeader title="운동 기록" sub="삼성헬스에서 확인한 운동을 직접 기록해서 나만의 이력을 쌓아보세요" />
      <Card>
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
          <Field label="날짜"><input type="date" className={inputCls} style={inputStyle} value={form.date} onChange={set("date")} /></Field>
          <Field label="운동 종류"><input className={inputCls} style={inputStyle} placeholder="걷기, 러닝, 근력운동…" value={form.type} onChange={set("type")} /></Field>
          <Field label="시간(분)"><input type="number" className={inputCls} style={inputStyle} value={form.duration} onChange={set("duration")} /></Field>
          <Field label="칼로리(kcal)"><input type="number" className={inputCls} style={inputStyle} value={form.calories} onChange={set("calories")} /></Field>
          <Field label="걸음 수"><input type="number" className={inputCls} style={inputStyle} value={form.steps} onChange={set("steps")} /></Field>
          <Field label="메모"><input className={inputCls} style={inputStyle} value={form.note} onChange={set("note")} /></Field>
        </div>
        <button onClick={submit} className="mt-3 flex items-center gap-1.5 text-sm px-3 py-1.5 rounded-md text-white" style={{ background: C.teal }}>
          <Plus size={14} /> 기록 추가
        </button>
      </Card>

      <div className="mt-4">
        {data.length === 0 ? (
          <EmptyState text="아직 운동 기록이 없어요" />
        ) : (
          data.map((d) => (
            <RowItem key={d.id} onDelete={() => onRemove(d.id)}>
              <div className="flex items-center gap-3 text-sm" style={{ fontFamily: "'Noto Sans KR', sans-serif" }}>
                <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: C.inkSoft, fontSize: 12 }}>{d.date}</span>
                <span style={{ fontWeight: 700, color: C.ink }}>{d.type}</span>
                <span style={{ color: C.inkSoft }}>{d.duration}분 · {d.calories}kcal{d.steps ? ` · ${d.steps}보` : ""}</span>
                {d.note && <span style={{ color: C.inkSoft }} className="truncate">— {d.note}</span>}
              </div>
            </RowItem>
          ))
        )}
      </div>
    </div>
  );
}

/* ---------- diet ---------- */

function DietTab({ data, onAdd, onRemove }) {
  const [form, setForm] = useState({ date: todayStr(), meal: "아침", food: "", calories: "", note: "" });
  const set = (k) => (e) => setForm({ ...form, [k]: e.target.value });

  const submit = () => {
    if (!form.food) return;
    onAdd(form);
    setForm({ date: todayStr(), meal: "아침", food: "", calories: "", note: "" });
  };

  return (
    <div>
      <SectionHeader title="식단 기록" sub="끼니별로 무엇을 먹었는지 가볍게 기록해요" />
      <Card>
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
          <Field label="날짜"><input type="date" className={inputCls} style={inputStyle} value={form.date} onChange={set("date")} /></Field>
          <Field label="끼니">
            <select className={inputCls} style={inputStyle} value={form.meal} onChange={set("meal")}>
              {["아침", "점심", "저녁", "간식"].map((m) => <option key={m}>{m}</option>)}
            </select>
          </Field>
          <Field label="칼로리(kcal)"><input type="number" className={inputCls} style={inputStyle} value={form.calories} onChange={set("calories")} /></Field>
          <Field label="음식"><input className={inputCls} style={inputStyle} value={form.food} onChange={set("food")} /></Field>
          <Field label="메모"><input className={inputCls} style={inputStyle} value={form.note} onChange={set("note")} /></Field>
        </div>
        <button onClick={submit} className="mt-3 flex items-center gap-1.5 text-sm px-3 py-1.5 rounded-md text-white" style={{ background: C.teal }}>
          <Plus size={14} /> 기록 추가
        </button>
      </Card>

      <div className="mt-4">
        {data.length === 0 ? (
          <EmptyState text="아직 식단 기록이 없어요" />
        ) : (
          data.map((d) => (
            <RowItem key={d.id} onDelete={() => onRemove(d.id)}>
              <div className="flex items-center gap-3 text-sm">
                <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: C.inkSoft, fontSize: 12 }}>{d.date}</span>
                <span className="px-1.5 py-0.5 rounded text-xs" style={{ background: C.tealSoft, color: C.teal }}>{d.meal}</span>
                <span style={{ fontWeight: 700, color: C.ink }}>{d.food}</span>
                <span style={{ color: C.inkSoft }}>{d.calories}kcal</span>
                {d.note && <span style={{ color: C.inkSoft }} className="truncate">— {d.note}</span>}
              </div>
            </RowItem>
          ))
        )}
      </div>
    </div>
  );
}

/* ---------- sleep ---------- */

function SleepTab({ data, onAdd, onRemove }) {
  const [form, setForm] = useState({ date: todayStr(), bedTime: "23:30", wakeTime: "07:00", quality: "보통", note: "" });
  const set = (k) => (e) => setForm({ ...form, [k]: e.target.value });

  const submit = () => {
    if (!form.bedTime || !form.wakeTime) return;
    const duration = sleepHours(form.bedTime, form.wakeTime);
    onAdd({ ...form, duration });
    setForm({ date: todayStr(), bedTime: "23:30", wakeTime: "07:00", quality: "보통", note: "" });
  };

  const preview = sleepHours(form.bedTime, form.wakeTime);

  return (
    <div>
      <SectionHeader title="수면 기록" sub="취침·기상 시간을 기록해 수면 패턴을 관리해요" />
      <Card>
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
          <Field label="날짜"><input type="date" className={inputCls} style={inputStyle} value={form.date} onChange={set("date")} /></Field>
          <Field label="취침 시간"><input type="time" className={inputCls} style={inputStyle} value={form.bedTime} onChange={set("bedTime")} /></Field>
          <Field label="기상 시간"><input type="time" className={inputCls} style={inputStyle} value={form.wakeTime} onChange={set("wakeTime")} /></Field>
          <Field label="수면의 질">
            <select className={inputCls} style={inputStyle} value={form.quality} onChange={set("quality")}>
              {["좋음", "보통", "나쁨"].map((q) => <option key={q}>{q}</option>)}
            </select>
          </Field>
          <Field label="메모"><input className={inputCls} style={inputStyle} value={form.note} onChange={set("note")} /></Field>
        </div>
        <div className="mt-3 flex items-center gap-3">
          <button onClick={submit} className="flex items-center gap-1.5 text-sm px-3 py-1.5 rounded-md text-white" style={{ background: C.teal }}>
            <Plus size={14} /> 기록 추가
          </button>
          {preview !== "" && (
            <span className="text-xs" style={{ color: C.inkSoft, fontFamily: "'IBM Plex Mono', monospace" }}>
              예상 수면시간: {preview}시간
            </span>
          )}
        </div>
      </Card>

      <div className="mt-4">
        {data.length === 0 ? (
          <EmptyState text="아직 수면 기록이 없어요" />
        ) : (
          data.map((d) => (
            <RowItem key={d.id} onDelete={() => onRemove(d.id)}>
              <div className="flex items-center gap-3 text-sm">
                <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: C.inkSoft, fontSize: 12 }}>{d.date}</span>
                <span style={{ fontWeight: 700, color: C.ink }}>{d.duration}시간</span>
                <span style={{ color: C.inkSoft }}>{d.bedTime} → {d.wakeTime} · {d.quality}</span>
                {d.note && <span style={{ color: C.inkSoft }} className="truncate">— {d.note}</span>}
              </div>
            </RowItem>
          ))
        )}
      </div>
    </div>
  );
}

/* ---------- checkup ---------- */

function CheckupTab({ data, onAdd, onRemove }) {
  const empty = { date: todayStr(), hospital: "", bp: "", glucose: "", cholesterol: "", liver: "", kidney: "", note: "" };
  const [form, setForm] = useState(empty);
  const set = (k) => (e) => setForm({ ...form, [k]: e.target.value });

  const submit = () => {
    if (!form.hospital) return;
    onAdd(form);
    setForm(empty);
  };

  return (
    <div>
      <SectionHeader title="건강검진 기록" sub="2년 주기 국가건강검진 등 임상 수치를 기록해요 (체성분은 인바디 탭에서 관리)" />
      <Card>
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
          <Field label="검진일"><input type="date" className={inputCls} style={inputStyle} value={form.date} onChange={set("date")} /></Field>
          <Field label="검진 기관"><input className={inputCls} style={inputStyle} value={form.hospital} onChange={set("hospital")} /></Field>
          <Field label="혈압(mmHg)"><input className={inputCls} style={inputStyle} placeholder="120/80" value={form.bp} onChange={set("bp")} /></Field>
          <Field label="공복혈당(mg/dL)"><input className={inputCls} style={inputStyle} value={form.glucose} onChange={set("glucose")} /></Field>
          <Field label="콜레스테롤(mg/dL)"><input className={inputCls} style={inputStyle} value={form.cholesterol} onChange={set("cholesterol")} /></Field>
          <Field label="간수치(AST/ALT)"><input className={inputCls} style={inputStyle} placeholder="예: 22/18" value={form.liver} onChange={set("liver")} /></Field>
          <Field label="신장수치(Creatinine)"><input className={inputCls} style={inputStyle} value={form.kidney} onChange={set("kidney")} /></Field>
        </div>
        <div className="mt-3">
          <Field label="종합 소견 / 메모">
            <textarea className={inputCls + " w-full"} style={inputStyle} rows={2} value={form.note} onChange={set("note")} />
          </Field>
        </div>
        <button onClick={submit} className="mt-3 flex items-center gap-1.5 text-sm px-3 py-1.5 rounded-md text-white" style={{ background: C.teal }}>
          <Plus size={14} /> 검진 기록 추가
        </button>
      </Card>

      <div className="mt-4">
        {data.length === 0 ? (
          <EmptyState text="아직 검진 기록이 없어요" />
        ) : (
          data.map((d) => (
            <RowItem key={d.id} onDelete={() => onRemove(d.id)}>
              <div className="text-sm">
                <div className="flex items-center gap-3">
                  <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: C.inkSoft, fontSize: 12 }}>{d.date}</span>
                  <span style={{ fontWeight: 700, color: C.ink }}>{d.hospital}</span>
                </div>
                <div className="text-xs mt-1" style={{ color: C.inkSoft }}>
                  혈압 {d.bp || "-"} · 혈당 {d.glucose || "-"} · 콜레스테롤 {d.cholesterol || "-"} · 간수치 {d.liver || "-"} · 신장수치 {d.kidney || "-"}
                </div>
                {d.note && <div className="text-xs mt-1" style={{ color: C.inkSoft }}>{d.note}</div>}
              </div>
            </RowItem>
          ))
        )}
      </div>
    </div>
  );
}

/* ---------- inbody ---------- */

function InBodyTab({ data, onAdd, onRemove }) {
  const empty = { date: todayStr(), place: "", weight: "", bodyFat: "", muscleMass: "", bmi: "", waist: "", note: "" };
  const [form, setForm] = useState(empty);
  const set = (k) => (e) => setForm({ ...form, [k]: e.target.value });

  const submit = () => {
    if (!form.weight) return;
    onAdd(form);
    setForm(empty);
  };

  return (
    <div>
      <SectionHeader title="인바디 기록" sub="체성분 측정 결과를 자주 기록해서 변화 추이를 확인해요" />
      <Card>
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
          <Field label="측정일"><input type="date" className={inputCls} style={inputStyle} value={form.date} onChange={set("date")} /></Field>
          <Field label="측정 장소"><input className={inputCls} style={inputStyle} placeholder="헬스장, 보건소…" value={form.place} onChange={set("place")} /></Field>
          <Field label="체중(kg)"><input className={inputCls} style={inputStyle} value={form.weight} onChange={set("weight")} /></Field>
          <Field label="체지방률(%)"><input className={inputCls} style={inputStyle} value={form.bodyFat} onChange={set("bodyFat")} /></Field>
          <Field label="골격근량(kg)"><input className={inputCls} style={inputStyle} value={form.muscleMass} onChange={set("muscleMass")} /></Field>
          <Field label="BMI"><input className={inputCls} style={inputStyle} value={form.bmi} onChange={set("bmi")} /></Field>
          <Field label="허리둘레(cm)"><input className={inputCls} style={inputStyle} value={form.waist} onChange={set("waist")} /></Field>
        </div>
        <div className="mt-3">
          <Field label="메모">
            <textarea className={inputCls + " w-full"} style={inputStyle} rows={2} value={form.note} onChange={set("note")} />
          </Field>
        </div>
        <button onClick={submit} className="mt-3 flex items-center gap-1.5 text-sm px-3 py-1.5 rounded-md text-white" style={{ background: C.teal }}>
          <Plus size={14} /> 인바디 기록 추가
        </button>
      </Card>

      <div className="mt-4">
        {data.length === 0 ? (
          <EmptyState text="아직 인바디 기록이 없어요" />
        ) : (
          data.map((d) => (
            <RowItem key={d.id} onDelete={() => onRemove(d.id)}>
              <div className="text-sm">
                <div className="flex items-center gap-3">
                  <span style={{ fontFamily: "'IBM Plex Mono', monospace", color: C.inkSoft, fontSize: 12 }}>{d.date}</span>
                  {d.place && <span style={{ color: C.inkSoft }}>{d.place}</span>}
                </div>
                <div className="text-xs mt-1" style={{ color: C.inkSoft }}>
                  체중 {d.weight || "-"}kg · 체지방 {d.bodyFat || "-"}% · 골격근 {d.muscleMass || "-"}kg · BMI {d.bmi || "-"} · 허리 {d.waist || "-"}cm
                </div>
                {d.note && <div className="text-xs mt-1" style={{ color: C.inkSoft }}>{d.note}</div>}
              </div>
            </RowItem>
          ))
        )}
      </div>
    </div>
  );
}

/* ---------- hospital ---------- */

function HospitalTab({ data, onAdd, onRemove }) {
  const [form, setForm] = useState({ hospitalName: "", department: "", cycleMonths: "", lastVisit: todayStr(), nextVisit: "", memo: "" });
  const set = (k) => (e) => setForm({ ...form, [k]: e.target.value });

  const submit = () => {
    if (!form.hospitalName) return;
    onAdd(form);
    setForm({ hospitalName: "", department: "", cycleMonths: "", lastVisit: todayStr(), nextVisit: "", memo: "" });
  };

  return (
    <div>
      <SectionHeader title="병원 진료 주기" sub="정기 진료 병원과 다음 방문일을 관리해요" />
      <Card>
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
          <Field label="병원명"><input className={inputCls} style={inputStyle} value={form.hospitalName} onChange={set("hospitalName")} /></Field>
          <Field label="진료과"><input className={inputCls} style={inputStyle} value={form.department} onChange={set("department")} /></Field>
          <Field label="진료 주기(개월)"><input type="number" className={inputCls} style={inputStyle} value={form.cycleMonths} onChange={set("cycleMonths")} /></Field>
          <Field label="최근 방문일"><input type="date" className={inputCls} style={inputStyle} value={form.lastVisit} onChange={set("lastVisit")} /></Field>
          <Field label="다음 방문 예정일"><input type="date" className={inputCls} style={inputStyle} value={form.nextVisit} onChange={set("nextVisit")} /></Field>
          <Field label="메모"><input className={inputCls} style={inputStyle} value={form.memo} onChange={set("memo")} /></Field>
        </div>
        <button onClick={submit} className="mt-3 flex items-center gap-1.5 text-sm px-3 py-1.5 rounded-md text-white" style={{ background: C.teal }}>
          <Plus size={14} /> 진료 일정 추가
        </button>
      </Card>
      <div className="mt-4">
        {data.length === 0 ? (
          <EmptyState text="등록된 병원 진료 일정이 없어요" />
        ) : (
          data.map((h) => (
            <RowItem key={h.id} onDelete={() => onRemove(h.id)}>
              <div className="flex items-center gap-3 text-sm">
                <span className="px-1.5 py-0.5 rounded text-xs shrink-0" style={{ background: C.alertSoft, color: C.alert, fontFamily: "'IBM Plex Mono', monospace" }}>
                  {ddayLabel(dday(h.nextVisit))}
                </span>
                <span style={{ fontWeight: 700, color: C.ink }}>{h.hospitalName}</span>
                <span style={{ color: C.inkSoft }}>{h.department} · {h.cycleMonths}개월 주기 · 다음 {h.nextVisit || "미정"}</span>
              </div>
              {h.memo && <div className="text-xs mt-1 pl-0.5" style={{ color: C.inkSoft }}>{h.memo}</div>}
            </RowItem>
          ))
        )}
      </div>
    </div>
  );
}

/* ---------- insurance ---------- */

function InsuranceTab({ data, onAdd, onRemove }) {
  const [form, setForm] = useState({ company: "", productName: "", type: "", premium: "", paymentDay: "", renewalDate: "", coverage: "" });
  const set = (k) => (e) => setForm({ ...form, [k]: e.target.value });

  const submit = () => {
    if (!form.company) return;
    onAdd(form);
    setForm({ company: "", productName: "", type: "", premium: "", paymentDay: "", renewalDate: "", coverage: "" });
  };

  return (
    <div>
      <SectionHeader title="보장성 보험" sub="가입한 보험의 보장 내용과 납입·갱신일을 관리해요" />
      <Card>
        <div className="grid grid-cols-1 sm:grid-cols-3 gap-3">
          <Field label="보험사"><input className={inputCls} style={inputStyle} value={form.company} onChange={set("company")} /></Field>
          <Field label="상품명"><input className={inputCls} style={inputStyle} value={form.productName} onChange={set("productName")} /></Field>
          <Field label="보험 종류"><input className={inputCls} style={inputStyle} placeholder="실비, 암, 종신…" value={form.type} onChange={set("type")} /></Field>
          <Field label="월 납입액(원)"><input type="number" className={inputCls} style={inputStyle} value={form.premium} onChange={set("premium")} /></Field>
          <Field label="납입일(매월)"><input type="number" className={inputCls} style={inputStyle} placeholder="예: 15" value={form.paymentDay} onChange={set("paymentDay")} /></Field>
          <Field label="다음 갱신일"><input type="date" className={inputCls} style={inputStyle} value={form.renewalDate} onChange={set("renewalDate")} /></Field>
        </div>
        <div className="mt-3">
          <Field label="주요 보장 내용">
            <textarea className={inputCls + " w-full"} style={inputStyle} rows={2} value={form.coverage} onChange={set("coverage")} />
          </Field>
        </div>
        <button onClick={submit} className="mt-3 flex items-center gap-1.5 text-sm px-3 py-1.5 rounded-md text-white" style={{ background: C.brass }}>
          <Plus size={14} /> 보험 추가
        </button>
      </Card>
      <div className="mt-4">
        {data.length === 0 ? (
          <EmptyState text="등록된 보험이 없어요" />
        ) : (
          data.map((i) => (
            <RowItem key={i.id} onDelete={() => onRemove(i.id)}>
              <div className="text-sm">
                <div className="flex items-center gap-3">
                  <span className="px-1.5 py-0.5 rounded text-xs shrink-0" style={{ background: C.brassSoft, color: C.brass, fontFamily: "'IBM Plex Mono', monospace" }}>
                    {ddayLabel(dday(i.renewalDate))}
                  </span>
                  <span style={{ fontWeight: 700, color: C.ink }}>{i.company} · {i.productName}</span>
                  <span style={{ color: C.inkSoft }}>{i.type} · 월 {Number(i.premium || 0).toLocaleString()}원 ({i.paymentDay}일)</span>
                </div>
                {i.coverage && <div className="text-xs mt-1" style={{ color: C.inkSoft }}>{i.coverage}</div>}
              </div>
            </RowItem>
          ))
        )}
      </div>
    </div>
  );
}
