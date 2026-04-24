import React, { useEffect, useMemo, useState } from "react";
import { createRoot } from "react-dom/client";
import * as XLSX from "xlsx";
import "./styles.css";

const DISPATCH_TYPES = ["商机", "有效线索", "销售支持", "零售商机", "零售有效线索", "头条商机", "头条有效线索", "定制"] as const;
type DispatchType = (typeof DISPATCH_TYPES)[number];

type TabId = "dashboard" | "imports" | "new" | "confirm" | "sales" | "rules" | "data" | "reports" | "settings";

type SalesRep = {
  id: string;
  city: string;
  department: string;
  name: string;
  gradeText: string;
  order: number;
};

type AttendanceRecord = {
  id: string;
  city: string;
  salesName: string;
  date: string;
  status: string;
};

type AssignmentRule = {
  id: string;
  city: string;
  ruleText: string;
};

type AttachmentRecord = {
  id: string;
  name: string;
  type: string;
  dataUrl: string;
};

type DispatchRecord = {
  id: string;
  sdrName: string;
  city: string;
  dispatchType: DispatchType;
  inviteTime: string;
  leadId: string;
  attachments: AttachmentRecord[];
  createdAt: string;
  recommendedSalesId: string | null;
  recommendedSalesName: string | null;
  candidateSalesIds: string[];
  skippedReasons: string[];
  recommendationNote: string;
  finalSalesId: string | null;
  finalSalesName: string | null;
  overrideReason: string;
  confirmedAt: string | null;
  status: "pending" | "confirmed";
};

type AppState = {
  rules: AssignmentRule[];
  salesReps: SalesRep[];
  attendance: AttendanceRecord[];
  dispatches: DispatchRecord[];
  cursors: Record<string, number>;
  imports: Record<string, { fileName: string; importedAt: string; count: number }>;
};

type Recommendation = {
  recommended: SalesRep | null;
  candidates: SalesRep[];
  skippedReasons: string[];
  note: string;
  cursorKey: string;
};

const DB_NAME = "dispatch-allocation-local";
const STORE_NAME = "state";
const STATE_KEY = "current";
const CURRENT_MONTH = new Date().toISOString().slice(0, 7);

const emptyState: AppState = {
  rules: [],
  salesReps: [],
  attendance: [],
  dispatches: [],
  cursors: {},
  imports: {},
};

function normalizeDispatchType(value: unknown): DispatchType {
  if (DISPATCH_TYPES.includes(value as DispatchType)) return value as DispatchType;
  if (value === "零售") return "零售商机";
  if (value === "头条") return "头条商机";
  return "商机";
}

function normalizeLoadedState(state: AppState): AppState {
  return {
    ...state,
    dispatches: state.dispatches.map((dispatch) => ({
      ...dispatch,
      dispatchType: normalizeDispatchType(dispatch.dispatchType),
    })),
  };
}

function createId(prefix: string) {
  return `${prefix}_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 9)}`;
}

function openDb(): Promise<IDBDatabase> {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open(DB_NAME, 1);
    request.onupgradeneeded = () => request.result.createObjectStore(STORE_NAME);
    request.onsuccess = () => resolve(request.result);
    request.onerror = () => reject(request.error);
  });
}

async function loadState(): Promise<AppState> {
  const db = await openDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readonly");
    const request = tx.objectStore(STORE_NAME).get(STATE_KEY);
    request.onsuccess = () => resolve(normalizeLoadedState({ ...emptyState, ...(request.result || {}) }));
    request.onerror = () => reject(request.error);
  });
}

async function saveState(state: AppState): Promise<void> {
  const db = await openDb();
  return new Promise((resolve, reject) => {
    const tx = db.transaction(STORE_NAME, "readwrite");
    tx.objectStore(STORE_NAME).put(state, STATE_KEY);
    tx.oncomplete = () => resolve();
    tx.onerror = () => reject(tx.error);
  });
}

function normalizeHeader(value: unknown) {
  return String(value ?? "").trim().replace(/\s/g, "");
}

function normalizeDate(value: unknown): string {
  if (value instanceof Date) return value.toISOString().slice(0, 10);
  if (typeof value === "number") {
    const parsed = XLSX.SSF.parse_date_code(value);
    if (parsed) return `${parsed.y}-${String(parsed.m).padStart(2, "0")}-${String(parsed.d).padStart(2, "0")}`;
  }
  const raw = String(value ?? "").trim();
  if (!raw) return "";
  const date = new Date(raw);
  if (!Number.isNaN(date.getTime())) return date.toISOString().slice(0, 10);
  return raw.replace(/[./]/g, "-").slice(0, 10);
}

function inviteDate(inviteTime: string) {
  return normalizeDate(inviteTime);
}

function getBaseGrade(gradeText: string) {
  const match = gradeText.match(/D1|D2|[ABC]/);
  return match?.[0] ?? "";
}

function isPresent(status: string) {
  return ["出勤", "在岗", "可接单"].some((keyword) => status.includes(keyword));
}

function monthOf(value: string) {
  return value ? value.slice(0, 7) : CURRENT_MONTH;
}

function getLeadKind(dispatchType: DispatchType) {
  if (dispatchType.includes("有效线索")) return "有效线索";
  if (dispatchType.includes("商机")) return "商机";
  return dispatchType;
}

function readWorkbookRows(file: File): Promise<Record<string, unknown>[]> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(reader.error);
    reader.onload = () => {
      const workbook = XLSX.read(reader.result, { type: "array", cellDates: true });
      const sheet = workbook.Sheets[workbook.SheetNames[0]];
      const rows = XLSX.utils.sheet_to_json<Record<string, unknown>>(sheet, { defval: "" });
      resolve(rows);
    };
    reader.readAsArrayBuffer(file);
  });
}

function getCell(row: Record<string, unknown>, names: string[]) {
  const target = Object.keys(row).find((key) => names.includes(normalizeHeader(key)));
  return target ? String(row[target] ?? "").trim() : "";
}

function parseRules(rows: Record<string, unknown>[]): AssignmentRule[] {
  const parsed = rows
    .map((row) => ({
      id: createId("rule"),
      city: getCell(row, ["城市"]),
      ruleText: getCell(row, ["规则"]),
    }))
    .filter((row) => row.city && row.ruleText);
  if (!parsed.length) throw new Error("分配规则需包含「城市」「规则」两列，且至少有一条有效数据。");
  return parsed;
}

function parseSales(rows: Record<string, unknown>[]): SalesRep[] {
  const parsed = rows
    .map((row, index) => ({
      id: createId("sales"),
      city: getCell(row, ["城市"]),
      department: getCell(row, ["小部", "部门"]),
      name: getCell(row, ["销售", "销售姓名", "姓名"]),
      gradeText: getCell(row, ["等级", "2604等级", "销售等级"]),
      order: index,
    }))
    .filter((row) => row.city && row.department && row.name && row.gradeText);
  if (!parsed.length) throw new Error("销售分档需包含「城市」「小部」「销售」「等级」列，可兼容「2604等级」。");
  return parsed;
}

function parseAttendance(rows: Record<string, unknown>[]): AttendanceRecord[] {
  const parsed = rows
    .map((row) => ({
      id: createId("att"),
      city: getCell(row, ["城市"]),
      salesName: getCell(row, ["销售", "销售姓名", "姓名"]),
      date: normalizeDate(row[Object.keys(row).find((key) => normalizeHeader(key) === "日期") || ""]),
      status: getCell(row, ["出勤状态", "状态"]),
    }))
    .filter((row) => row.city && row.salesName && row.date && row.status);
  if (!parsed.length) throw new Error("销售出勤表需包含「城市」「销售」「日期」「出勤状态」列，且至少有一条有效数据。");
  return parsed;
}

function hasAttendanceData(state: AppState, city: string, date: string) {
  return state.attendance.some((record) => record.city === city && record.date === date);
}

function getSkipReason(rep: SalesRep, dispatchType: DispatchType, state: AppState, date: string): string | null {
  const cityHasAttendance = hasAttendanceData(state, rep.city, date);
  if (cityHasAttendance) {
    const attendance = state.attendance.find(
      (record) => record.city === rep.city && record.salesName === rep.name && record.date === date,
    );
    if (!attendance) return `${rep.name}：邀约日无出勤记录`;
    if (!isPresent(attendance.status)) return `${rep.name}：出勤状态为 ${attendance.status}`;
  }

  const grade = rep.gradeText;
  const baseGrade = getBaseGrade(grade);
  const leadKind = getLeadKind(dispatchType);
  if (dispatchType.startsWith("零售") && !grade.includes("零售")) return `${rep.name}：等级不含零售标签`;
  if (dispatchType.startsWith("头条") && !grade.includes("头条")) return `${rep.name}：等级不含头条标签`;
  if (dispatchType === "销售支持" && !grade.includes("空白")) return `${rep.name}：等级不含空白标签`;
  if (leadKind === "有效线索" && baseGrade === "A") return `${rep.name}：A档不接有效线索`;
  if (leadKind === "商机" && baseGrade === "C") return `${rep.name}：C档不接商机`;
  return null;
}

function rotatePick(candidates: SalesRep[], cursor: number) {
  if (!candidates.length) return null;
  return candidates[cursor % candidates.length];
}

function recommendAssignment(state: AppState, input: Pick<DispatchRecord, "city" | "dispatchType" | "inviteTime">): Recommendation {
  const date = inviteDate(input.inviteTime);
  const citySales = state.salesReps.filter((rep) => rep.city === input.city).sort((a, b) => a.order - b.order);
  const cursorKey = `${input.city}:${input.dispatchType}`;
  const skippedReasons: string[] = [];

  if (!citySales.length) {
    return {
      recommended: null,
      candidates: [],
      skippedReasons: [`${input.city || "当前城市"}没有销售分档名单`],
      note: "暂无可分配销售，请先导入对应城市的销售分档列表。",
      cursorKey,
    };
  }

  const eligible = citySales.filter((rep) => {
    const reason = getSkipReason(rep, input.dispatchType, state, date);
    if (reason) skippedReasons.push(reason);
    return !reason;
  });

  if (!eligible.length) {
    return {
      recommended: null,
      candidates: [],
      skippedReasons,
      note: "暂无可分配销售，所有销售均因出勤或等级规则被跳过。",
      cursorKey,
    };
  }

  if (input.dispatchType === "定制") {
    const month = monthOf(input.inviteTime);
    const byDept = new Map<string, number>();
    for (const rep of eligible) byDept.set(rep.department, 0);
    state.dispatches
      .filter((item) => item.status === "confirmed" && item.city === input.city && item.dispatchType === "定制" && monthOf(item.inviteTime) === month)
      .forEach((item) => {
        const finalRep = state.salesReps.find((rep) => rep.id === item.finalSalesId);
        if (finalRep) byDept.set(finalRep.department, (byDept.get(finalRep.department) || 0) + 1);
      });
    const minCount = Math.min(...Array.from(byDept.values()));
    const targetDept = Array.from(byDept.entries())
      .filter(([, count]) => count === minCount)
      .map(([dept]) => dept)
      .sort((a, b) => a.localeCompare(b, "zh-Hans-CN"))[0];
    const deptCandidates = eligible.filter((rep) => rep.department === targetDept);
    const recommended = rotatePick(deptCandidates, state.cursors[cursorKey] || 0);
    return {
      recommended,
      candidates: deptCandidates,
      skippedReasons,
      cursorKey,
      note: `定制线索优先分配给本月定制量最少的小部「${targetDept}」，再按销售列表顺序轮询。`,
    };
  }

  const recommended = rotatePick(eligible, state.cursors[cursorKey] || 0);
  return {
    recommended,
    candidates: eligible,
    skippedReasons,
    cursorKey,
    note: `按「${input.city} / ${input.dispatchType}」销售列表顺序轮询，已过滤出勤和等级规则。`,
  };
}

function nextCursorFor(state: AppState, cursorKey: string, candidates: SalesRep[], finalSalesId: string | null) {
  if (!finalSalesId || !candidates.length) return state.cursors[cursorKey] || 0;
  const index = candidates.findIndex((rep) => rep.id === finalSalesId);
  return index >= 0 ? index + 1 : (state.cursors[cursorKey] || 0) + 1;
}

function fileToAttachment(file: File): Promise<AttachmentRecord> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(reader.error);
    reader.onload = () =>
      resolve({
        id: createId("file"),
        name: file.name,
        type: file.type,
        dataUrl: String(reader.result || ""),
      });
    reader.readAsDataURL(file);
  });
}

function exportWorkbook(state: AppState, month: string, cityFilter: string) {
  const confirmed = state.dispatches.filter(
    (item) => item.status === "confirmed" && monthOf(item.inviteTime) === month && (!cityFilter || item.city === cityFilter),
  );
  const summaryRows = buildDashboardRows(state, month, cityFilter).map((row) => ({
    月份: month,
    城市: row.city,
    销售: row.name,
    小部: row.department,
    ...Object.fromEntries(DISPATCH_TYPES.map((type) => [type, row.counts[type] || 0])),
    合计: row.total,
  }));
  const detailRows = confirmed.map((item) => ({
    派单ID: item.id,
    SDR姓名: item.sdrName,
    城市: item.city,
    派单类型: item.dispatchType,
    邀约时间: item.inviteTime,
    线索ID: item.leadId,
    推荐销售: item.recommendedSalesName || "",
    最终销售: item.finalSalesName || "",
    是否改派: item.recommendedSalesId !== item.finalSalesId ? "是" : "否",
    改派原因: item.overrideReason,
    确认时间: item.confirmedAt || "",
    附件数量: item.attachments.length,
    附件文件名: item.attachments.map((file) => file.name).join("；"),
  }));
  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(summaryRows), "月度看板");
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.json_to_sheet(detailRows), "派单明细");
  XLSX.writeFile(workbook, `派单分配_${month}${cityFilter ? `_${cityFilter}` : ""}.xlsx`);
}

function buildDashboardRows(state: AppState, month: string, city: string) {
  return state.salesReps
    .filter((rep) => !city || rep.city === city)
    .map((rep) => {
      const counts = Object.fromEntries(DISPATCH_TYPES.map((type) => [type, 0])) as Record<DispatchType, number>;
      state.dispatches
        .filter(
          (item) =>
            item.status === "confirmed" &&
            item.finalSalesId === rep.id &&
            monthOf(item.inviteTime) === month,
        )
        .forEach((item) => {
          counts[item.dispatchType] += 1;
        });
      const total = DISPATCH_TYPES.reduce((sum, type) => sum + counts[type], 0);
      return { ...rep, counts, total };
    })
    .sort((a, b) => b.total - a.total || a.city.localeCompare(b.city, "zh-Hans-CN") || a.order - b.order);
}

function dateKey(value: string | Date) {
  const date = value instanceof Date ? value : new Date(value);
  if (Number.isNaN(date.getTime())) return "";
  const year = date.getFullYear();
  const month = String(date.getMonth() + 1).padStart(2, "0");
  const day = String(date.getDate()).padStart(2, "0");
  return `${year}-${month}-${day}`;
}

function previousDateKey() {
  const date = new Date();
  date.setDate(date.getDate() - 1);
  return dateKey(date);
}

function compareText(current: number, previous: number) {
  if (!previous && !current) return "无变化";
  if (!previous) return current ? "新增" : "无变化";
  const diff = ((current - previous) / previous) * 100;
  return `${diff >= 0 ? "↑" : "↓"} ${Math.abs(diff).toFixed(1)}%`;
}

function isUp(compare: string) {
  return compare.startsWith("↑") || compare === "新增";
}

function App() {
  const [state, setState] = useState<AppState>(emptyState);
  const [activeTab, setActiveTab] = useState<TabId>("dashboard");
  const [notice, setNotice] = useState("");
  const [loading, setLoading] = useState(true);
  const [selectedMonth, setSelectedMonth] = useState(CURRENT_MONTH);

  useEffect(() => {
    loadState()
      .then(setState)
      .catch((error) => setNotice(`读取本地数据失败：${error.message}`))
      .finally(() => setLoading(false));
  }, []);

  useEffect(() => {
    if (!loading) saveState(state).catch((error) => setNotice(`保存本地数据失败：${error.message}`));
  }, [state, loading]);

  const cities = useMemo(() => Array.from(new Set(state.salesReps.map((rep) => rep.city))).filter(Boolean), [state.salesReps]);
  const pendingCount = state.dispatches.filter((item) => item.status === "pending").length;

  const updateState = (updater: (current: AppState) => AppState, message?: string) => {
    setState((current) => updater(current));
    if (message) setNotice(message);
  };

  if (loading) return <div className="loading">正在载入本地派单系统...</div>;

  const navItems: Array<[TabId, string, string]> = [
    ["dashboard", "商机分配", "▣"],
    ["imports", "商机池", "▤"],
    ["new", "派单记录", "▥"],
    ["confirm", `确认记录${pendingCount ? ` ${pendingCount}` : ""}`, "✓"],
    ["sales", "销售管理", "□"],
    ["rules", "规则管理", "□"],
    ["data", "数据管理", "□"],
    ["reports", "报表中心", "□"],
    ["settings", "系统设置", "□"],
  ];
  const confirmedCount = state.dispatches.filter((item) => item.status === "confirmed").length;

  return (
    <main className="app-shell">
      <aside className="sidebar" aria-label="主导航">
        <div className="brand-lockup">
          <div className="brand-mark">∑</div>
          <div>
            <strong>商机分配系统</strong>
          </div>
        </div>
        <nav className="side-nav">
          {navItems.map(([id, label, icon]) => (
            <button key={id} className={activeTab === id ? "active" : ""} onClick={() => setActiveTab(id)}>
              <span>{icon}</span>
              <strong>{label}</strong>
            </button>
          ))}
        </nav>
        <div className="sidebar-footer">
          <div className="user-chip">
            <span className="avatar light">张</span>
            <div>
              <strong>张伟</strong>
              <small>运营管理员</small>
            </div>
          </div>
        </div>
      </aside>

      <section className="main-stage">
        <header className="topbar">
          <h1>{activeTab === "dashboard" ? "商机分配" : navItems.find(([id]) => id === activeTab)?.[1]}</h1>
          <div className="top-actions">
            <input className="month-picker" type="month" value={selectedMonth} onChange={(event) => setSelectedMonth(event.target.value)} />
            <button type="button" className="icon-button" aria-label="通知">
              ♢
              {pendingCount > 0 && <span>{pendingCount}</span>}
            </button>
            <button type="button" className="operator-button">运营中心⌄</button>
          </div>
        </header>

        {notice && (
          <div className="notice" role="status">
            <span>{notice}</span>
            <button onClick={() => setNotice("")}>关闭</button>
          </div>
        )}

        {activeTab === "imports" && <ImportPanel state={state} updateState={updateState} />}
        {activeTab === "new" && <NewDispatchPanel state={state} cities={cities} updateState={updateState} goConfirm={() => setActiveTab("confirm")} />}
        {activeTab === "confirm" && <ConfirmPanel state={state} updateState={updateState} />}
        {activeTab === "dashboard" && (
          <OverviewPanel
            state={state}
            month={selectedMonth}
            pendingCount={pendingCount}
            confirmedCount={confirmedCount}
            onImport={() => setActiveTab("imports")}
            onNew={() => setActiveTab("new")}
            onConfirm={() => setActiveTab("confirm")}
            onDashboard={() => setActiveTab("reports")}
          />
        )}
        {activeTab === "sales" && <SalesManagementPanel state={state} />}
        {activeTab === "rules" && <RuleManagementPanel state={state} />}
        {activeTab === "data" && <DataManagementPanel state={state} />}
        {activeTab === "reports" && <DashboardPanel state={state} cities={cities} />}
        {activeTab === "settings" && <SettingsPanel />}
      </section>
    </main>
  );
}

function StatCard({ label, value, compare, muted = false }: { label: string; value: string | number; compare: string; muted?: boolean }) {
  return (
    <div className="stat-card">
      <span>{label}</span>
      <strong>{value}</strong>
      <small>{compare.includes("%") || compare === "新增" ? "对比项" : "状态"} <em className={isUp(compare) ? "up" : "down"}>{compare}</em></small>
      <i className={muted ? "muted-icon" : ""}>▥</i>
    </div>
  );
}

function OverviewPanel({ state, month, pendingCount, confirmedCount, onImport, onNew, onConfirm, onDashboard }: { state: AppState; month: string; pendingCount: number; confirmedCount: number; onImport: () => void; onNew: () => void; onConfirm: () => void; onDashboard: () => void }) {
  const today = dateKey(new Date());
  const yesterday = previousDateKey();
  const todayCreated = state.dispatches.filter((item) => dateKey(item.createdAt) === today).length;
  const yesterdayCreated = state.dispatches.filter((item) => dateKey(item.createdAt) === yesterday).length;
  const monthDispatches = state.dispatches.filter((item) => monthOf(item.inviteTime || item.createdAt) === month);
  const monthConfirmed = monthDispatches.filter((item) => item.status === "confirmed");
  const previousMonthDispatches = state.dispatches.filter((item) => {
    const date = new Date(`${month}-01T00:00:00`);
    date.setMonth(date.getMonth() - 1);
    return monthOf(item.inviteTime || item.createdAt) === date.toISOString().slice(0, 7);
  });
  const pendingWithoutRecommendation = state.dispatches.filter((item) => item.status === "pending" && !item.recommendedSalesId).length;
  const monthOverride = monthConfirmed.filter((item) => item.overrideReason).length;
  const confirmRate = monthDispatches.length ? `${((monthConfirmed.length / monthDispatches.length) * 100).toFixed(1)}%` : "0%";
  const tableRows = state.dispatches.slice(0, 8).map((item, index) => {
    return {
        id: item.leadId,
        name: item.dispatchType,
        customer: item.sdrName,
        region: item.city,
        sales: item.recommendedSalesName || "—",
        type: item.recommendedSalesName ? "已推荐" : "无推荐",
        score: item.recommendedSalesName ? 92 - index * 6 : "—",
      };
  });
  const pendingRows = state.dispatches.filter((item) => item.status === "pending").slice(0, 5);
  const recommendedPending = state.dispatches.filter((item) => item.status === "pending" && item.recommendedSalesId).length;
  const latest = state.dispatches[0];
  const chartData = Array.from({ length: 9 }, (_, index) => {
    const day = String((index + 1) * 3).padStart(2, "0");
    return monthConfirmed.filter((item) => inviteDate(item.inviteTime).slice(0, 7) === month && inviteDate(item.inviteTime).endsWith(day)).length;
  });

  return (
    <section className="overview-page">
      <div className="kpi-grid">
        <StatCard label="今日新建派单" value={todayCreated} compare={compareText(todayCreated, yesterdayCreated)} />
        <StatCard label="待补推荐派单" value={pendingWithoutRecommendation} compare={pendingWithoutRecommendation ? "需处理" : "无待处理"} muted />
        <StatCard label="待确认派单" value={pendingCount} compare={pendingCount ? "需确认" : "无待确认"} />
        <StatCard label="本月已分配" value={monthConfirmed.length.toLocaleString()} compare={compareText(monthConfirmed.length, previousMonthDispatches.filter((item) => item.status === "confirmed").length)} />
        <StatCard label="本月确认率" value={confirmRate} compare={`${monthConfirmed.length}/${monthDispatches.length}`} />
        <StatCard label="本月改派派单" value={monthOverride} compare={monthOverride ? "有改派" : "无改派"} />
      </div>

      <div className="process-strip">
        <ProcessStep icon="↓" title="数据导入" desc="导入商机数据到系统" button="去导入" onClick={onImport} />
        <ProcessStep icon="▣" title="新建派单" desc="基于规则或手动创建派单" button="去新建" onClick={onNew} />
        <ProcessStep icon="✓" title="派单确认" desc="销售确认或退回商机" badge={`待确认 ${pendingCount}`} button="去确认" onClick={onConfirm} />
        <ProcessStep icon="⌁" title="月度看板" desc="查看分配分析与趋势" button="去查看" onClick={onDashboard} />
      </div>

      <div className="overview-grid">
        <section className="panel recommendation-board">
          <h2>推荐销售 <span>ⓘ</span></h2>
          <div className="summary-row">
            <div className="big-count">
              <span>本次派单商机</span>
              <strong>{pendingCount}</strong>
            </div>
            <div className="rule-summary">
              <p>最近规则：{latest ? `${latest.city} / ${latest.dispatchType}` : "暂无派单记录"}</p>
              <p>创建时间：{latest ? latest.createdAt.slice(0, 16).replace("T", " ") : "—"}</p>
              <p>邀约时间：{latest?.inviteTime || "—"}</p>
            </div>
            <div className="result-summary">
              <div title="已找到推荐销售的待确认派单数"><strong>{recommendedPending}</strong><span>已推荐</span></div>
              <div title="仍需人工确认最终销售的派单数"><strong>{pendingCount}</strong><span>待确认</span></div>
              <div title="当前规则下没有找到可接单销售"><strong>{pendingWithoutRecommendation}</strong><span>无推荐</span></div>
              <MiniDonut recommended={recommendedPending} total={pendingCount} />
            </div>
          </div>

          <div className="table-toolbar">
            <button className="primary">一键派单</button>
            <button>调整推荐</button>
            <select defaultValue="all"><option value="all">全部推荐结果</option></select>
            <button className="export-button">⇩ 导出 Excel</button>
            <button className="square-button">⚙</button>
          </div>

          <div className="table-scroll">
            <table>
              <thead>
                <tr><th><input type="checkbox" /></th><th>商机编号</th><th>商机名称</th><th>客户名称</th><th>所属区域</th><th>推荐销售</th><th>推荐状态</th><th>推荐分数</th><th>操作</th></tr>
              </thead>
              <tbody>
                {tableRows.length ? tableRows.map((row) => (
                  <tr key={row.id}>
                    <td><input type="checkbox" /></td>
                    <td>{row.id}</td>
                    <td>{row.name}</td>
                    <td>{row.customer}</td>
                    <td>{row.region}</td>
                    <td>{row.sales}</td>
                    <td><span className={`type-pill ${row.type === "无推荐" ? "empty" : ""}`}>{row.type}</span></td>
                    <td>{row.score}</td>
                    <td><a>查看</a> <a>派单</a></td>
                  </tr>
                )) : <tr><td colSpan={9} className="empty-cell">暂无派单记录。请先导入销售分档并新建派单。</td></tr>}
              </tbody>
            </table>
          </div>
        </section>

        <aside className="right-column">
          <section className="panel mini-dashboard">
            <h2>月度看板 <button>›</button></h2>
            <p>商机分配趋势</p>
            <MiniChart values={chartData} />
            <div className="mini-metrics">
              <div><span>分配数量</span><strong>{monthDispatches.length}</strong></div>
              <div><span>确认数量</span><strong>{monthConfirmed.length}</strong></div>
              <div><span>确认率</span><strong>{confirmRate}</strong></div>
            </div>
          </section>

          <section className="panel pending-list">
            <h2>待确认派单（{pendingCount}） <a onClick={onConfirm}>查看全部 ›</a></h2>
            {pendingRows.length ? pendingRows.map((row) => (
              <article key={row.id}>
                <input type="checkbox" />
                <div><strong>{row.dispatchType}</strong><small>待确认</small></div>
                <span>{row.sdrName}</span>
                <span>{row.city}</span>
                <time>{row.createdAt.slice(5, 16).replace("T", " ")}</time>
              </article>
            )) : <p className="empty-hint">暂无待确认派单。</p>}
            <button className="primary">批量确认</button>
          </section>
        </aside>
      </div>
    </section>
  );
}

function ProcessStep({ icon, title, desc, badge, button, onClick }: { icon: string; title: string; desc: string; badge?: string; button: string; onClick?: () => void }) {
  return (
    <article className="process-step">
      <span>{icon}</span>
      <div>
        <h3>{title} {badge && <em>{badge}</em>}</h3>
        <p>{desc}</p>
      </div>
      <button onClick={onClick}>{button}</button>
    </article>
  );
}

function MiniDonut({ recommended, total }: { recommended: number; total: number }) {
  const degree = total ? Math.round((recommended / total) * 360) : 0;
  return <div className="mini-donut" style={{ background: `conic-gradient(var(--green) 0 ${degree}deg, #cbd5df ${degree}deg 360deg)` }} aria-hidden="true" />;
}

function MiniChart({ values }: { values: number[] }) {
  const max = Math.max(...values, 1);
  return (
    <div className="mini-chart" aria-hidden="true">
      {values.map((value, index) => <i key={index} style={{ height: `${Math.max(4, (value / max) * 90)}%` }} />)}
      <svg viewBox="0 0 260 120" preserveAspectRatio="none">
        <polyline points={values.map((value, index) => `${(260 / Math.max(values.length - 1, 1)) * index},${110 - (value / max) * 85}`).join(" ")} />
      </svg>
    </div>
  );
}

function SalesManagementPanel({ state }: { state: AppState }) {
  return (
    <section className="workspace stack">
      <section className="panel table-panel"><h2>销售管理</h2><div className="table-scroll"><table><thead><tr><th>城市</th><th>小部</th><th>销售</th><th>等级</th><th>轮询顺序</th></tr></thead><tbody>{state.salesReps.length ? state.salesReps.map((rep) => <tr key={rep.id}><td>{rep.city}</td><td>{rep.department}</td><td>{rep.name}</td><td>{rep.gradeText}</td><td>{rep.order + 1}</td></tr>) : <tr><td colSpan={5} className="empty-cell">暂无销售数据，请先在商机池导入销售分档列表。</td></tr>}</tbody></table></div></section>
    </section>
  );
}

function RuleManagementPanel({ state }: { state: AppState }) {
  return (
    <section className="workspace stack">
      <section className="panel"><h2>规则管理</h2><div className="rule-list">{state.rules.length ? state.rules.map((rule) => <article key={rule.id}><strong>{rule.city}</strong><span>{rule.ruleText}</span></article>) : <p className="muted">暂无规则数据，请先导入分配规则。</p>}</div></section>
    </section>
  );
}

function DataManagementPanel({ state }: { state: AppState }) {
  const importItems = [["分配规则", state.imports.rules], ["销售分档", state.imports.sales], ["销售出勤", state.imports.attendance]] as const;
  return (
    <section className="workspace import-grid">
      {importItems.map(([label, item]) => <section className="panel import-card" key={label}><h2>{label}</h2>{item ? <div className="import-status"><strong>{item.count}</strong><span>{item.fileName}</span><small>{item.importedAt}</small></div> : <p className="muted">未导入</p>}</section>)}
      <section className="panel import-card"><h2>派单记录</h2><div className="import-status"><strong>{state.dispatches.length}</strong><span>本地 IndexedDB</span><small>浏览器内保存</small></div></section>
    </section>
  );
}

function SettingsPanel() {
  return (
    <section className="workspace stack">
      <section className="panel">
        <h2>系统设置</h2>
        <p>当前版本为本地浏览器工作台，所有规则、销售、出勤、派单和附件保存在 IndexedDB。换浏览器、清理站点数据或更换设备后，需要重新导入基础数据。</p>
        <p>实际业务配置入口目前是商机池里的导入区和确认记录里的人工复核区。</p>
      </section>
    </section>
  );
}

function ImportPanel({ state, updateState }: { state: AppState; updateState: (updater: (current: AppState) => AppState, message?: string) => void }) {
  const [error, setError] = useState("");

  async function handleImport(kind: "rules" | "sales" | "attendance", file: File | null) {
    if (!file) return;
    setError("");
    try {
      const rows = await readWorkbookRows(file);
      const importedAt = new Date().toLocaleString("zh-CN");
      if (kind === "rules") {
        const rules = parseRules(rows);
        updateState((current) => ({ ...current, rules, imports: { ...current.imports, rules: { fileName: file.name, importedAt, count: rules.length } } }), `已导入 ${rules.length} 条分配规则。`);
      } else if (kind === "sales") {
        const salesReps = parseSales(rows);
        updateState((current) => ({ ...current, salesReps, imports: { ...current.imports, sales: { fileName: file.name, importedAt, count: salesReps.length } } }), `已导入 ${salesReps.length} 名销售。`);
      } else {
        const attendance = parseAttendance(rows);
        updateState((current) => ({ ...current, attendance, imports: { ...current.imports, attendance: { fileName: file.name, importedAt, count: attendance.length } } }), `已导入 ${attendance.length} 条出勤记录。`);
      }
    } catch (err) {
      setError(err instanceof Error ? err.message : "导入失败，请检查 Excel 格式。");
    }
  }

  function clearData() {
    if (!window.confirm("确定清空所有导入数据、派单记录和附件吗？此操作不可撤销。")) return;
    updateState(() => emptyState, "已清空本地数据。");
  }

  return (
    <section className="workspace import-grid">
      <ImportCard title="分配规则" hint="字段：城市、规则" status={state.imports.rules} onFile={(file) => handleImport("rules", file)} />
      <ImportCard title="销售分档列表" hint="字段：城市、小部、销售、等级；兼容 2604等级" status={state.imports.sales} onFile={(file) => handleImport("sales", file)} />
      <ImportCard title="销售出勤表" hint="字段：城市、销售、日期、出勤状态" status={state.imports.attendance} onFile={(file) => handleImport("attendance", file)} />
      <section className="panel danger-panel">
        <h2>本地数据</h2>
        <p>数据保存在当前浏览器 IndexedDB。换浏览器或清理站点数据后需要重新导入。</p>
        <button className="danger" onClick={clearData}>清空全部数据</button>
        {error && <p className="error-text">{error}</p>}
      </section>
      <section className="panel wide">
        <h2>已导入规则预览</h2>
        <div className="rule-list">
          {state.rules.length ? state.rules.map((rule) => <article key={rule.id}><strong>{rule.city}</strong><span>{rule.ruleText}</span></article>) : <p className="muted">还没有导入分配规则。</p>}
        </div>
      </section>
    </section>
  );
}

function ImportCard({ title, hint, status, onFile }: { title: string; hint: string; status?: { fileName: string; importedAt: string; count: number }; onFile: (file: File | null) => void }) {
  return (
    <section className="panel import-card">
      <h2>{title}</h2>
      <p>{hint}</p>
      <label className="file-button">
        选择 Excel
        <input type="file" accept=".xlsx,.xls,.csv" onChange={(event) => onFile(event.target.files?.[0] || null)} />
      </label>
      {status ? (
        <div className="import-status">
          <strong>{status.count}</strong>
          <span>{status.fileName}</span>
          <small>{status.importedAt}</small>
        </div>
      ) : (
        <p className="muted">未导入</p>
      )}
    </section>
  );
}

function NewDispatchPanel({ state, cities, updateState, goConfirm }: { state: AppState; cities: string[]; updateState: (updater: (current: AppState) => AppState, message?: string) => void; goConfirm: () => void }) {
  const [form, setForm] = useState({
    sdrName: "",
    city: cities[0] || "",
    dispatchType: "商机" as DispatchType,
    inviteTime: "",
    leadId: "",
  });
  const [files, setFiles] = useState<File[]>([]);
  const recommendation = useMemo(() => recommendAssignment(state, { city: form.city, dispatchType: form.dispatchType, inviteTime: form.inviteTime }), [state, form.city, form.dispatchType, form.inviteTime]);

  useEffect(() => {
    if (!form.city && cities[0]) setForm((current) => ({ ...current, city: cities[0] }));
  }, [cities, form.city]);

  async function submit(event: React.FormEvent) {
    event.preventDefault();
    if (!form.sdrName || !form.city || !form.inviteTime || !form.leadId) return;
    const attachments = await Promise.all(files.map(fileToAttachment));
    const record: DispatchRecord = {
      id: createId("dispatch"),
      ...form,
      attachments,
      createdAt: new Date().toISOString(),
      recommendedSalesId: recommendation.recommended?.id || null,
      recommendedSalesName: recommendation.recommended?.name || null,
      candidateSalesIds: recommendation.candidates.map((rep) => rep.id),
      skippedReasons: recommendation.skippedReasons,
      recommendationNote: recommendation.note,
      finalSalesId: null,
      finalSalesName: null,
      overrideReason: "",
      confirmedAt: null,
      status: "pending",
    };
    updateState((current) => ({ ...current, dispatches: [record, ...current.dispatches] }), recommendation.recommended ? `已生成推荐：${recommendation.recommended.name}。` : "已保存待确认派单，但暂无可推荐销售。");
    setFiles([]);
    setForm((current) => ({ ...current, sdrName: "", leadId: "" }));
    goConfirm();
  }

  return (
    <section className="workspace split">
      <form className="panel dispatch-form" onSubmit={submit}>
        <h2>新建派单</h2>
        <Field label="SDR 姓名"><input value={form.sdrName} onChange={(e) => setForm({ ...form, sdrName: e.target.value })} required /></Field>
        <Field label="城市"><select value={form.city} onChange={(e) => setForm({ ...form, city: e.target.value })} required disabled={!cities.length}>{cities.map((city) => <option key={city}>{city}</option>)}</select></Field>
        {!cities.length && <p className="error-text">请先导入销售分档列表，再选择派单城市。</p>}
        <Field label="派单类型"><div className="segmented">{DISPATCH_TYPES.map((type) => <button type="button" key={type} className={form.dispatchType === type ? "active" : ""} onClick={() => setForm({ ...form, dispatchType: type })}>{type}</button>)}</div></Field>
        <Field label="邀约时间"><input type="datetime-local" value={form.inviteTime} onChange={(e) => setForm({ ...form, inviteTime: e.target.value })} required /></Field>
        <Field label="线索 ID"><input value={form.leadId} onChange={(e) => setForm({ ...form, leadId: e.target.value })} required /></Field>
        <Field label="附件截图"><input type="file" accept="image/*" multiple onChange={(e) => setFiles(Array.from(e.target.files || []))} /></Field>
        <button className="primary" type="submit" disabled={!recommendation.recommended}>生成待确认派单</button>
        {!recommendation.recommended && <p className="error-text">当前条件暂无可推荐销售，仍需先补齐名单或出勤数据。</p>}
      </form>
      <RecommendationCard recommendation={recommendation} />
    </section>
  );
}

function Field({ label, children }: { label: string; children: React.ReactNode }) {
  return <label className="field"><span>{label}</span>{children}</label>;
}

function RecommendationCard({ recommendation }: { recommendation: Recommendation }) {
  return (
    <section className="panel recommendation">
      <h2>推荐结果</h2>
      <div className={recommendation.recommended ? "hero-result" : "hero-result empty"}>
        <span>推荐销售</span>
        <strong>{recommendation.recommended?.name || "暂无"}</strong>
        <small>{recommendation.recommended ? `${recommendation.recommended.department} / ${recommendation.recommended.gradeText}` : "请检查城市、出勤或等级规则"}</small>
      </div>
      <p>{recommendation.note}</p>
      <h3>候选销售</h3>
      <div className="chip-row">{recommendation.candidates.map((rep) => <span key={rep.id}>{rep.name}</span>)}</div>
      <h3>跳过原因</h3>
      <ul className="reason-list">{recommendation.skippedReasons.slice(0, 12).map((reason) => <li key={reason}>{reason}</li>)}</ul>
    </section>
  );
}

function ConfirmPanel({ state, updateState }: { state: AppState; updateState: (updater: (current: AppState) => AppState, message?: string) => void }) {
  const pending = state.dispatches.filter((item) => item.status === "pending");

  function confirm(record: DispatchRecord, finalSalesId: string, overrideReason: string) {
    const finalRep = state.salesReps.find((rep) => rep.id === finalSalesId);
    const candidates = state.salesReps.filter((rep) => record.candidateSalesIds.includes(rep.id)).sort((a, b) => a.order - b.order);
    const cursorKey = `${record.city}:${record.dispatchType}`;
    const isOverride = finalSalesId !== record.recommendedSalesId;
    if (!finalRep) return;
    if (isOverride && !overrideReason.trim()) {
      window.alert("改派必须填写原因。");
      return;
    }
    updateState((current) => ({
      ...current,
      dispatches: current.dispatches.map((item) =>
        item.id === record.id
          ? { ...item, finalSalesId, finalSalesName: finalRep.name, overrideReason: isOverride ? overrideReason.trim() : "", confirmedAt: new Date().toISOString(), status: "confirmed" }
          : item,
      ),
      cursors: { ...current.cursors, [cursorKey]: nextCursorFor(current, cursorKey, candidates, finalSalesId) },
    }), `已确认分配给 ${finalRep.name}。`);
  }

  return (
    <section className="workspace stack">
      {pending.length ? pending.map((record) => <PendingCard key={record.id} record={record} state={state} onConfirm={confirm} />) : <section className="panel empty-state"><h2>没有待确认派单</h2><p>新建派单后会在这里进行最终确认。</p></section>}
    </section>
  );
}

function PendingCard({ record, state, onConfirm }: { record: DispatchRecord; state: AppState; onConfirm: (record: DispatchRecord, finalSalesId: string, overrideReason: string) => void }) {
  const candidates = state.salesReps.filter((rep) => record.candidateSalesIds.includes(rep.id));
  const [finalSalesId, setFinalSalesId] = useState(record.recommendedSalesId || candidates[0]?.id || "");
  const [reason, setReason] = useState("");
  const isOverride = finalSalesId !== record.recommendedSalesId;

  return (
    <article className="panel pending-card">
      <div className="pending-main">
        <div>
          <p className="eyebrow">{record.city} · {record.dispatchType}</p>
          <h2>{record.leadId}</h2>
          <p>SDR：{record.sdrName} · 邀约：{record.inviteTime}</p>
        </div>
        <div className="recommended-badge">推荐：{record.recommendedSalesName || "暂无"}</div>
      </div>
      <p>{record.recommendationNote}</p>
      <div className="confirm-grid">
        <Field label="最终销售">
          <select value={finalSalesId} onChange={(e) => setFinalSalesId(e.target.value)} disabled={!candidates.length}>
            {candidates.map((rep) => <option key={rep.id} value={rep.id}>{rep.name} / {rep.department} / {rep.gradeText}</option>)}
          </select>
        </Field>
        <Field label="改派原因">
          <input value={reason} onChange={(e) => setReason(e.target.value)} placeholder={isOverride ? "改派时必填" : "未改派可留空"} />
        </Field>
      </div>
      <div className="attachment-strip">
        {record.attachments.map((file) => <a key={file.id} href={file.dataUrl} target="_blank" rel="noreferrer">{file.name}</a>)}
      </div>
      <button className="primary" disabled={!finalSalesId || !candidates.length} onClick={() => onConfirm(record, finalSalesId, reason)}>确认分配</button>
    </article>
  );
}

function DashboardPanel({ state, cities }: { state: AppState; cities: string[] }) {
  const [month, setMonth] = useState(CURRENT_MONTH);
  const [city, setCity] = useState("");
  const rows = useMemo(() => buildDashboardRows(state, month, city), [state, month, city]);
  const details = state.dispatches.filter((item) => item.status === "confirmed" && monthOf(item.inviteTime) === month && (!city || item.city === city));

  return (
    <section className="workspace stack">
      <section className="panel dashboard-controls">
        <Field label="月份"><input type="month" value={month} onChange={(e) => setMonth(e.target.value)} /></Field>
        <Field label="城市"><select value={city} onChange={(e) => setCity(e.target.value)}><option value="">全部城市</option>{cities.map((item) => <option key={item}>{item}</option>)}</select></Field>
        <button className="primary" onClick={() => exportWorkbook(state, month, city)}>导出 Excel</button>
      </section>
      <section className="panel table-panel">
        <h2>月度看板</h2>
        <div className="table-scroll">
          <table>
            <thead><tr><th>城市</th><th>销售</th><th>小部</th>{DISPATCH_TYPES.map((type) => <th key={type}>{type}</th>)}<th>合计</th></tr></thead>
            <tbody>
              {rows.map((row) => <tr key={row.id}><td>{row.city}</td><td>{row.name}</td><td>{row.department}</td>{DISPATCH_TYPES.map((type) => <td key={type}>{row.counts[type]}</td>)}<td><strong>{row.total}</strong></td></tr>)}
            </tbody>
          </table>
        </div>
      </section>
      <section className="panel table-panel">
        <h2>派单明细</h2>
        <div className="table-scroll">
          <table>
            <thead><tr><th>线索ID</th><th>类型</th><th>城市</th><th>SDR</th><th>推荐</th><th>最终</th><th>确认时间</th><th>改派原因</th></tr></thead>
            <tbody>
              {details.map((item) => <tr key={item.id}><td>{item.leadId}</td><td>{item.dispatchType}</td><td>{item.city}</td><td>{item.sdrName}</td><td>{item.recommendedSalesName}</td><td>{item.finalSalesName}</td><td>{item.confirmedAt?.slice(0, 19).replace("T", " ")}</td><td>{item.overrideReason}</td></tr>)}
            </tbody>
          </table>
        </div>
      </section>
    </section>
  );
}

createRoot(document.getElementById("root")!).render(<App />);
