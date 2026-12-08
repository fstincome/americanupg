import { useState, useMemo } from "react";
import { exportStatisticsExcel } from "@/lib/stats-export";
import { Button } from "@/components/ui/button";
import { FileSpreadsheet } from "lucide-react";
import { toast } from "sonner";
import { useVisitors, useVisits, ROOM_LABELS, computeOccupancy } from "@/lib/supabase-store";
import type { Visit, RoomType } from "@/lib/supabase-store";
import { supabase } from "@/integrations/supabase/client";
import { useQuery } from "@tanstack/react-query";
import { Users, TrendingUp, Calendar, Clock, Monitor, DoorOpen, TreePine, ArrowUpRight, ArrowDownRight, GraduationCap, ClipboardCheck, LogIn, LogOut, Activity } from "lucide-react";
import { Tabs, TabsList, TabsTrigger } from "@/components/ui/tabs";
import { Select, SelectContent, SelectItem, SelectTrigger, SelectValue } from "@/components/ui/select";
import {
  BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer,
  LineChart, Line, PieChart, Pie, Cell, AreaChart, Area,
  CartesianGrid, Legend, LabelList,
} from "recharts";
import { VisitorListDialog, VisitorListItem } from "@/components/VisitorListDialog";


type Period = "today" | "week" | "month" | "all" | "custom";

function isoDay(d: Date) {
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}-${String(d.getDate()).padStart(2, "0")}`;
}

function fmtIsoDay(iso: string) {
  if (!iso) return "—";
  const d = new Date(`${iso}T00:00:00`);
  return isNaN(d.getTime()) ? "—" : d.toLocaleDateString("en-US", { day: "2-digit", month: "short", year: "numeric" });
}

function customBounds(from: string, to: string): [Date, Date] | null {
  if (!from || !to) return null;
  const a = new Date(`${from}T00:00:00`);
  const b = new Date(`${to}T23:59:59.999`);
  if (isNaN(a.getTime()) || isNaN(b.getTime())) return null;
  return a <= b ? [a, b] : [b, a];
}

function getStartDate(period: Period): Date | null {
  const now = new Date();
  if (period === "today") {
    return new Date(now.getFullYear(), now.getMonth(), now.getDate());
  }
  if (period === "week") {
    const d = new Date(now);
    d.setDate(d.getDate() - 7);
    return d;
  }
  if (period === "month") {
    const d = new Date(now);
    d.setMonth(d.getMonth() - 1);
    return d;
  }
  return null;
}

function getPreviousPeriodStart(period: Period): [Date, Date] | null {
  const now = new Date();
  if (period === "today") {
    const start = new Date(now.getFullYear(), now.getMonth(), now.getDate() - 1);
    const end = new Date(now.getFullYear(), now.getMonth(), now.getDate());
    return [start, end];
  }
  if (period === "week") {
    const end = new Date(now);
    end.setDate(end.getDate() - 7);
    const start = new Date(end);
    start.setDate(start.getDate() - 7);
    return [start, end];
  }
  if (period === "month") {
    const end = new Date(now);
    end.setMonth(end.getMonth() - 1);
    const start = new Date(end);
    start.setMonth(start.getMonth() - 1);
    return [start, end];
  }
  return null;
}

export default function Statistics() {
  const { data: visitors = [] } = useVisitors();
  const { data: visits = [] } = useVisits();

  const [exporting, setExporting] = useState(false);
  const [period, setPeriod] = useState<Period>("week");
  const [selectedMonth, setSelectedMonth] = useState(() => {
    const now = new Date();
    return `${now.getFullYear()}-${String(now.getMonth() + 1).padStart(2, "0")}`;
  });
  const [customRange, setCustomRange] = useState(() => {
    const to = new Date();
    const from = new Date();
    from.setDate(from.getDate() - 6);
    return { from: isoDay(from), to: isoDay(to) };
  });

  // Program attendance data
  const { data: allSessions = [] } = useQuery({
    queryKey: ["stats_program_sessions"],
    queryFn: async () => {
      const { data, error } = await supabase.from("program_sessions").select("id, session_date, program_id");
      if (error) throw error;
      return (data ?? []) as { id: string; session_date: string; program_id: string }[];
    },
  });

  const { data: allProgAttendance = [] } = useQuery({
    queryKey: ["stats_program_attendance"],
    queryFn: async () => {
      const { data, error } = await supabase.from("program_attendance").select("id, session_id, status, room");
      if (error) throw error;
      return (data ?? []) as { id: string; session_id: string; status: string; room: string | null }[];
    },
  });

  const { data: allPrograms = [] } = useQuery({
    queryKey: ["stats_programs"],
    queryFn: async () => {
      const { data, error } = await supabase.from("programs").select("id, name");
      if (error) throw error;
      return (data ?? []) as { id: string; name: string }[];
    },
  });

  const filteredVisits = useMemo(() => {
    if (period === "month" && selectedMonth) {
      return visits.filter((v) => v.timestamp.startsWith(selectedMonth));
    }
    if (period === "custom") {
      const bounds = customBounds(customRange.from, customRange.to);
      if (!bounds) return [];
      const [start, end] = bounds;
      return visits.filter((v) => {
        const d = new Date(v.timestamp);
        return d >= start && d <= end;
      });
    }
    const start = getStartDate(period);
    if (!start) return visits;
    return visits.filter((v) => new Date(v.timestamp) >= start);
  }, [visits, period, selectedMonth, customRange]);

  const prevPeriodVisits = useMemo(() => {
    if (period === "custom") {
      const bounds = customBounds(customRange.from, customRange.to);
      if (!bounds) return [];
      const [start, end] = bounds;
      const span = end.getTime() - start.getTime();
      const prevEnd = new Date(start.getTime() - 1);
      const prevStart = new Date(prevEnd.getTime() - span);
      return visits.filter((v) => {
        const d = new Date(v.timestamp);
        return d >= prevStart && d <= prevEnd;
      });
    }
    const range = getPreviousPeriodStart(period);
    if (!range) return [];
    const [start, end] = range;
    return visits.filter((v) => {
      const d = new Date(v.timestamp);
      return d >= start && d < end;
    });
  }, [visits, period, customRange]);

  const checkIns = filteredVisits.filter((v) => v.action === "check_in");
  const checkOuts = filteredVisits.filter((v) => v.action === "check_out");
  const prevCheckIns = prevPeriodVisits.filter((v) => v.action === "check_in");
  const uniqueVisitorIds = [...new Set(checkIns.map((v) => v.visitor_id))];
  const uniqueVisitors = uniqueVisitorIds.length;
  const prevUniqueVisitors = new Set(prevCheckIns.map((v) => v.visitor_id)).size;

  const rawLabCheckIns = checkIns.filter((v) => v.room === "computer_lab").length;
  const rawMultiCheckIns = checkIns.filter((v) => v.room === "multipurpose_room").length;
  const rawGardenCheckIns = checkIns.filter((v) => v.room === "garden").length;

  // Currently inside (live, not filtered by period)
  const currentlyInsideIds = useMemo(() => {
    const all = new Set<string>();
    (["center", "computer_lab", "multipurpose_room", "garden"] as RoomType[]).forEach((r) => {
      computeOccupancy(visits, r).forEach((id) => all.add(id));
    });
    return all;
  }, [visits]);

  const [listDialog, setListDialog] = useState<{ title: string; description?: string; items: VisitorListItem[] } | null>(null);
  const openList = (title: string, items: VisitorListItem[], description?: string) =>
    setListDialog({ title, items, description });

  const getVisitorName = (vid: string) => visitors.find((v) => v.visitor_id === vid)?.full_name || vid;
  const visitsToItems = (vs: Visit[]): VisitorListItem[] =>
    vs.slice().sort((a, b) => b.timestamp.localeCompare(a.timestamp)).map((v) => ({
      id: `${v.id}`,
      name: getVisitorName(v.visitor_id),
      subtitle: `${ROOM_LABELS[v.room as RoomType] || v.room} · ${new Date(v.timestamp).toLocaleString("en-US", { day: "2-digit", month: "short", hour: "2-digit", minute: "2-digit" })}`,
    }));
  const idsToItems = (ids: string[]): VisitorListItem[] =>
    ids.map((id) => {
      const v = visitors.find((vis) => vis.visitor_id === id);
      return { id, name: v?.full_name || id, subtitle: v?.occupation };
    });




  // Program attendance filtered by period
  const filteredSessionIds = useMemo(() => {
    if (period === "custom") {
      const bounds = customBounds(customRange.from, customRange.to);
      if (!bounds) return [];
      const [start, end] = bounds;
      return allSessions
        .filter(s => {
          const d = new Date(`${s.session_date}T00:00:00`);
          return d >= start && d <= end;
        })
        .map(s => s.id);
    }
    const start = period === "month" && selectedMonth ? null : getStartDate(period);
    return allSessions
      .filter(s => {
        if (period === "month" && selectedMonth) return s.session_date.startsWith(selectedMonth);
        if (!start) return true;
        return new Date(s.session_date) >= start;
      })
      .map(s => s.id);
  }, [allSessions, period, selectedMonth, customRange]);

  const filteredProgAttendance = useMemo(() => {
    const ids = new Set(filteredSessionIds);
    return allProgAttendance.filter(a => ids.has(a.session_id));
  }, [allProgAttendance, filteredSessionIds]);

  const progPresent = filteredProgAttendance.filter(a => a.status === "present").length;
  const progAbsent = filteredProgAttendance.filter(a => a.status === "absent").length;
  const progTotal = filteredProgAttendance.length;
  const progRate = progTotal > 0 ? Math.round((progPresent / progTotal) * 100) : 0;
  const progLabCount = filteredProgAttendance.filter(a => a.status === "present" && a.room === "computer_lab").length;
  const progMultiCount = filteredProgAttendance.filter(a => a.status === "present" && a.room === "multipurpose_room").length;
  const progGardenCount = filteredProgAttendance.filter(a => a.status === "present" && a.room === "garden").length;

  // Merged room counts (visits + program)
  const labCheckIns = rawLabCheckIns + progLabCount;
  const multiCheckIns = rawMultiCheckIns + progMultiCount;
  const gardenCheckIns = rawGardenCheckIns + progGardenCount;

  const comparePercent = (current: number, prev: number) => {
    if (prev === 0) return current > 0 ? 100 : 0;
    return Math.round(((current - prev) / prev) * 100);
  };

  const totalChange = comparePercent(checkIns.length, prevCheckIns.length);
  const visitorChange = comparePercent(uniqueVisitors, prevUniqueVisitors);

  // Top visitors
  const visitorCount: Record<string, number> = {};
  checkIns.forEach((v) => { visitorCount[v.visitor_id] = (visitorCount[v.visitor_id] || 0) + 1; });
  const topVisitors = Object.entries(visitorCount)
    .sort((a, b) => b[1] - a[1])
    .slice(0, 8)
    .map(([id, count]) => {
      const v = visitors.find((vis) => vis.visitor_id === id);
      return { name: v?.full_name || id, count };
    });

  // Occupation distribution
  const occCount: Record<string, number> = {};
  const relevantVisitorIds = new Set(checkIns.map((v) => v.visitor_id));
  visitors.filter((v) => relevantVisitorIds.has(v.visitor_id)).forEach((v) => {
    occCount[v.occupation] = (occCount[v.occupation] || 0) + 1;
  });
  const occupationData = Object.entries(occCount)
    .sort((a, b) => b[1] - a[1])
    .slice(0, 6)
    .map(([name, value]) => ({ name, value }));

  const COLORS = ["hsl(234,85%,60%)", "hsl(174,62%,47%)", "hsl(142,64%,43%)", "hsl(38,92%,50%)", "hsl(0,72%,55%)", "hsl(280,65%,55%)"];

  // Daily trend data (check-ins + check-outs + unique)
  const dailyTrend = useMemo(() => {
    const dayMap: Record<string, { lab: number; multi: number; garden: number; center: number; total: number; checkouts: number; uniqueSet: Set<string> }> = {};
    filteredVisits.forEach((v) => {
      const day = v.timestamp.split("T")[0];
      if (!dayMap[day]) dayMap[day] = { lab: 0, multi: 0, garden: 0, center: 0, total: 0, checkouts: 0, uniqueSet: new Set() };
      if (v.action === "check_out") {
        dayMap[day].checkouts++;
        return;
      }
      dayMap[day].total++;
      dayMap[day].uniqueSet.add(v.visitor_id);
      if (v.room === "computer_lab") dayMap[day].lab++;
      else if (v.room === "multipurpose_room") dayMap[day].multi++;
      else if (v.room === "garden") dayMap[day].garden++;
      else if (v.room === "center") dayMap[day].center++;
    });
    return Object.entries(dayMap)
      .sort((a, b) => a[0].localeCompare(b[0]))
      .map(([date, data]) => ({
        date: new Date(date).toLocaleDateString("en-US", { day: "2-digit", month: "short" }),
        rawDate: date,
        lab: data.lab,
        multi: data.multi,
        garden: data.garden,
        center: data.center,
        total: data.total,
        checkouts: data.checkouts,
        unique: data.uniqueSet.size,
        inside: Math.max(0, data.total - data.checkouts),
      }));
  }, [filteredVisits]);

  // Hourly distribution
  const hourlyDist = Array.from({ length: 13 }, (_, i) => {
    const hour = i + 7;
    const inHour = (v: Visit) => new Date(v.timestamp).getHours() === hour;
    return {
      hour: `${hour}h`,
      labo: checkIns.filter((v) => v.room === "computer_lab" && inHour(v)).length,
      poly: checkIns.filter((v) => v.room === "multipurpose_room" && inHour(v)).length,
      jardin: checkIns.filter((v) => v.room === "garden" && inHour(v)).length,
      center: checkIns.filter((v) => v.room === "center" && inHour(v)).length,
      outs: checkOuts.filter(inHour).length,
      total: checkIns.filter(inHour).length,
    };
  });

  // Room distribution for pie chart
  const roomDistribution = [
    { name: "Computer Lab", value: labCheckIns },
    { name: "Discussion Room", value: multiCheckIns },
    { name: "Reading Lounge", value: gardenCheckIns },
  ].filter((d) => d.value > 0);

  // Peak hour
  const peakHour = hourlyDist.reduce((max, h) => {
    const total = h.labo + h.poly + h.jardin;
    return total > (max.total || 0) ? { hour: h.hour, total } : max;
  }, { hour: "-", total: 0 });

  // Average daily visitors
  const daysCount = Math.max(dailyTrend.length, 1);
  const avgDaily = Math.round(checkIns.length / daysCount);

  // Gender distribution for period
  const genderCount: Record<string, number> = {};
  visitors.filter((v) => relevantVisitorIds.has(v.visitor_id)).forEach((v) => {
    const g = v.gender === "male" ? "Male" : v.gender === "female" ? "Female" : "Other";
    genderCount[g] = (genderCount[g] || 0) + 1;
  });
  const genderData = Object.entries(genderCount).map(([name, value]) => ({ name, value }));

  // Neighborhood distribution
  const neighborhoodCount: Record<string, number> = {};
  visitors.filter((v) => relevantVisitorIds.has(v.visitor_id)).forEach((v) => {
    neighborhoodCount[v.neighborhood] = (neighborhoodCount[v.neighborhood] || 0) + 1;
  });
  const neighborhoodData = Object.entries(neighborhoodCount)
    .sort((a, b) => b[1] - a[1])
    .slice(0, 6)
    .map(([name, value]) => ({ name, value }));

  // Age distribution
  const ageGroups: Record<string, number> = {};
  const now = new Date();
  visitors.filter((v) => relevantVisitorIds.has(v.visitor_id) && v.date_of_birth).forEach((v) => {
    const birth = new Date(v.date_of_birth!);
    const age = Math.floor((now.getTime() - birth.getTime()) / (365.25 * 24 * 60 * 60 * 1000));
    let group: string;
    if (age < 15) group = "< 15";
    else if (age < 20) group = "15-19";
    else if (age < 25) group = "20-24";
    else if (age < 30) group = "25-29";
    else if (age < 40) group = "30-39";
    else group = "40+";
    ageGroups[group] = (ageGroups[group] || 0) + 1;
  });
  const ageOrder = ["< 15", "15-19", "20-24", "25-29", "30-39", "40+"];
  const ageData = ageOrder
    .filter((g) => ageGroups[g])
    .map((name) => ({ name, value: ageGroups[name] || 0 }));

  // Month options
  const monthOptions = useMemo(() => {
    const months = new Set<string>();
    visits.forEach((v) => {
      months.add(v.timestamp.substring(0, 7));
    });
    return Array.from(months).sort().reverse();
  }, [visits]);

  const tooltipStyle = { borderRadius: "12px", border: "none", boxShadow: "0 10px 25px -5px rgb(0 0 0 / 0.1)" };
  const periodLabel =
    period === "today" ? "today"
    : period === "week" ? "this week"
    : period === "month" ? "this month"
    : period === "custom" ? `from ${fmtIsoDay(customRange.from)} to ${fmtIsoDay(customRange.to)}`
    : "all time";

  return (
    <div className="space-y-6 animate-fade-in">
      <div className="flex flex-col gap-4 sm:flex-row sm:items-end sm:justify-between">
        <div className="page-header">
          <h1 className="page-title">Statistics</h1>
          <p className="page-subtitle">Analytics and attendance trends</p>
        </div>
        <div className="flex flex-wrap items-center gap-3">
          <Button variant="outline" size="sm" disabled={exporting} onClick={async () => {
            setExporting(true);
            try { await exportStatisticsExcel(filteredVisits, periodLabel); toast.success("Excel export downloaded"); }
            catch (e: any) { toast.error(e?.message || "Export failed"); }
            finally { setExporting(false); }
          }}>
            <FileSpreadsheet className="mr-2 h-4 w-4" />{exporting ? "Exporting..." : "Export Excel"}
          </Button>
          <Tabs value={period} onValueChange={(v) => setPeriod(v as Period)}>
            <TabsList className="rounded-xl">
              <TabsTrigger value="today" className="rounded-lg text-xs">Today</TabsTrigger>
              <TabsTrigger value="week" className="rounded-lg text-xs">Week</TabsTrigger>
              <TabsTrigger value="month" className="rounded-lg text-xs">Month</TabsTrigger>
              <TabsTrigger value="custom" className="rounded-lg text-xs">Custom</TabsTrigger>
              <TabsTrigger value="all" className="rounded-lg text-xs">All</TabsTrigger>
            </TabsList>
          </Tabs>
          {period === "custom" && (
            <div className="flex flex-wrap items-center gap-2 rounded-xl border border-border bg-card/60 px-3 py-1.5">
              <label className="text-[11px] font-semibold uppercase tracking-wide text-muted-foreground" htmlFor="stats-from">
                From
              </label>
              <input
                id="stats-from"
                type="date"
                value={customRange.from}
                max={customRange.to}
                onChange={(e) => setCustomRange((r) => ({ ...r, from: e.target.value }))}
                className="h-8 w-[150px] rounded-lg border border-input bg-background px-2 text-xs"
              />
              <label className="text-[11px] font-semibold uppercase tracking-wide text-muted-foreground" htmlFor="stats-to">
                To
              </label>
              <input
                id="stats-to"
                type="date"
                value={customRange.to}
                min={customRange.from}
                onChange={(e) => setCustomRange((r) => ({ ...r, to: e.target.value }))}
                className="h-8 w-[150px] rounded-lg border border-input bg-background px-2 text-xs"
              />
            </div>
          )}
          {period === "month" && (
            <Select value={selectedMonth} onValueChange={setSelectedMonth}>
              <SelectTrigger className="w-[140px] rounded-xl h-9 text-xs">
                <SelectValue />
              </SelectTrigger>
              <SelectContent>
                {monthOptions.map((m) => (
                  <SelectItem key={m} value={m}>
                    {new Date(m + "-01").toLocaleDateString("en-US", { month: "long", year: "numeric" })}
                  </SelectItem>
                ))}
              </SelectContent>
            </Select>
          )}
        </div>
      </div>

      {/* KPI cards with comparison */}
      <div className="grid grid-cols-2 gap-4 lg:grid-cols-4">
        <KpiCard
          icon={Users}
          label="Unique visitors"
          value={uniqueVisitors}
          change={visitorChange}
          period={period}
          onClick={() => openList("Unique visitors", idsToItems(uniqueVisitorIds), `Distinct members — ${periodLabel}`)}
        />
        <KpiCard
          icon={TrendingUp}
          label="Total check-ins"
          value={checkIns.length}
          change={totalChange}
          period={period}
          onClick={() => openList("Total check-ins", visitsToItems(checkIns), periodLabel)}
        />
        <KpiCard icon={Clock} label="Avg / day" value={avgDaily} />
        <KpiCard icon={Calendar} label="Peak hour" value={peakHour.hour} subtitle={`${peakHour.total} check-ins`} />
      </div>

      {/* Check-ins vs Check-outs */}
      <div className="grid grid-cols-3 gap-4">
        <KpiCard
          icon={LogIn}
          label="Check-ins"
          value={checkIns.length}
          onClick={() => openList("Check-ins", visitsToItems(checkIns), periodLabel)}
        />
        <KpiCard
          icon={LogOut}
          label="Check-outs"
          value={checkOuts.length}
          onClick={() => openList("Check-outs", visitsToItems(checkOuts), periodLabel)}
        />
        <KpiCard
          icon={Activity}
          label="Currently inside"
          value={currentlyInsideIds.size}
          subtitle="Live, all rooms"
          onClick={() => openList("Currently inside", idsToItems(Array.from(currentlyInsideIds)), "Check-ins minus check-outs")}
        />
      </div>

      {/* Room breakdown */}
      <div className="grid grid-cols-3 gap-4">
        <RoomStat
          icon={Monitor}
          label="Computer Lab"
          value={labCheckIns}
          color="primary"
          onClick={() => openList("Computer Lab — check-ins", visitsToItems(checkIns.filter((v) => v.room === "computer_lab")), periodLabel)}
        />
        <RoomStat
          icon={DoorOpen}
          label="Discussion Room"
          value={multiCheckIns}
          color="accent"
          onClick={() => openList("Discussion Room — check-ins", visitsToItems(checkIns.filter((v) => v.room === "multipurpose_room")), periodLabel)}
        />
        <RoomStat
          icon={TreePine}
          label="Reading Lounge"
          value={gardenCheckIns}
          color="garden"
          onClick={() => openList("Reading Lounge — check-ins", visitsToItems(checkIns.filter((v) => v.room === "garden")), periodLabel)}
        />
      </div>





      {/* Program Attendance */}
      {progTotal > 0 && (
        <>
          <div className="page-header">
            <h2 className="text-base font-semibold text-foreground flex items-center gap-2">
              <GraduationCap className="h-5 w-5 text-primary" />
              Program Attendance
            </h2>
          </div>
          <div className="grid grid-cols-2 gap-4 lg:grid-cols-4">
            <KpiCard icon={ClipboardCheck} label="Attendance rate" value={`${progRate}%`} />
            <KpiCard icon={GraduationCap} label="Present" value={progPresent} />
            <KpiCard icon={Users} label="Absent" value={progAbsent} />
            <KpiCard icon={Calendar} label="Total check-ins" value={progTotal} />
          </div>
          <div className="grid grid-cols-3 gap-4">
            <RoomStat icon={Monitor} label="Computer Lab (Prog)" value={progLabCount} color="primary" />
            <RoomStat icon={DoorOpen} label="Discussion Room (Prog)" value={progMultiCount} color="accent" />
            <RoomStat icon={TreePine} label="Reading Lounge (Prog)" value={progGardenCount} color="garden" />
          </div>
        </>
      )}
      <div className="grid gap-5 lg:grid-cols-2">
        <div className="stat-card">
          <div className="mb-4 flex items-start justify-between gap-3">
            <div>
              <h3 className="text-sm font-semibold text-foreground">Attendance trend</h3>
              <p className="text-[11px] text-muted-foreground">Daily check-ins vs check-outs · {periodLabel}</p>
            </div>
            <div className="flex gap-3 text-[11px]">
              <span className="text-muted-foreground">In: <b className="text-primary">{checkIns.length}</b></span>
              <span className="text-muted-foreground">Out: <b className="text-red-500">{checkOuts.length}</b></span>
              <span className="text-muted-foreground">Unique: <b className="text-foreground">{uniqueVisitors}</b></span>
            </div>
          </div>
          <ResponsiveContainer width="100%" height={240}>
            <AreaChart data={dailyTrend} margin={{ top: 5, right: 10, left: -10, bottom: 0 }}>
              <defs>
                <linearGradient id="gradTotal" x1="0" y1="0" x2="0" y2="1">
                  <stop offset="5%" stopColor="hsl(234,85%,60%)" stopOpacity={0.35} />
                  <stop offset="95%" stopColor="hsl(234,85%,60%)" stopOpacity={0} />
                </linearGradient>
                <linearGradient id="gradOut" x1="0" y1="0" x2="0" y2="1">
                  <stop offset="5%" stopColor="hsl(0,72%,55%)" stopOpacity={0.25} />
                  <stop offset="95%" stopColor="hsl(0,72%,55%)" stopOpacity={0} />
                </linearGradient>
              </defs>
              <CartesianGrid strokeDasharray="3 3" stroke="hsl(var(--border))" vertical={false} />
              <XAxis dataKey="date" tick={{ fontSize: 10 }} axisLine={false} tickLine={false} />
              <YAxis tick={{ fontSize: 10 }} allowDecimals={false} axisLine={false} tickLine={false} />
              <Tooltip contentStyle={tooltipStyle} />
              <Legend wrapperStyle={{ fontSize: 11 }} iconType="circle" />
              <Area type="monotone" dataKey="total" stroke="hsl(234,85%,60%)" strokeWidth={2} fill="url(#gradTotal)" name="Check-ins" />
              <Area type="monotone" dataKey="checkouts" stroke="hsl(0,72%,55%)" strokeWidth={2} fill="url(#gradOut)" name="Check-outs" />
              <Line type="monotone" dataKey="unique" stroke="hsl(38,92%,50%)" strokeWidth={2} dot={{ r: 2 }} name="Unique" />
            </AreaChart>
          </ResponsiveContainer>
        </div>

        <div className="stat-card">
          <div className="mb-4 flex items-start justify-between gap-3">
            <div>
              <h3 className="text-sm font-semibold text-foreground">Attendance by room</h3>
              <p className="text-[11px] text-muted-foreground">Stacked daily check-ins per space</p>
            </div>
            <div className="flex gap-3 text-[11px]">
              <span className="text-muted-foreground">Lab: <b>{rawLabCheckIns}</b></span>
              <span className="text-muted-foreground">Disc: <b>{rawMultiCheckIns}</b></span>
              <span className="text-muted-foreground">Read: <b>{rawGardenCheckIns}</b></span>
            </div>
          </div>
          <ResponsiveContainer width="100%" height={240}>
            <BarChart data={dailyTrend} margin={{ top: 5, right: 10, left: -10, bottom: 0 }}>
              <CartesianGrid strokeDasharray="3 3" stroke="hsl(var(--border))" vertical={false} />
              <XAxis dataKey="date" tick={{ fontSize: 10 }} axisLine={false} tickLine={false} />
              <YAxis tick={{ fontSize: 10 }} allowDecimals={false} axisLine={false} tickLine={false} />
              <Tooltip contentStyle={tooltipStyle} />
              <Legend wrapperStyle={{ fontSize: 11 }} iconType="circle" />
              <Bar dataKey="center" fill="hsl(214,88%,40%)" radius={[0, 0, 0, 0]} name="Center" stackId="a" />
              <Bar dataKey="lab" fill="hsl(234,85%,60%)" radius={[0, 0, 0, 0]} name="Computer Lab" stackId="a" />
              <Bar dataKey="multi" fill="hsl(174,62%,47%)" radius={[0, 0, 0, 0]} name="Discussion Room" stackId="a" />
              <Bar dataKey="garden" fill="hsl(142,64%,43%)" radius={[3, 3, 0, 0]} name="Reading Lounge" stackId="a" />
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>

      {/* Charts row 2 */}
      <div className="grid gap-5 lg:grid-cols-3">
        <div className="stat-card">
          <div className="mb-4 flex items-start justify-between gap-3">
            <div>
              <h3 className="text-sm font-semibold text-foreground">Hourly usage</h3>
              <p className="text-[11px] text-muted-foreground">Peak: <b className="text-primary">{peakHour.hour}</b> · {peakHour.total} check-ins</p>
            </div>
          </div>
          <ResponsiveContainer width="100%" height={220}>
            <BarChart data={hourlyDist} margin={{ top: 15, right: 5, left: -15, bottom: 0 }}>
              <CartesianGrid strokeDasharray="3 3" stroke="hsl(var(--border))" vertical={false} />
              <XAxis dataKey="hour" tick={{ fontSize: 10 }} axisLine={false} tickLine={false} />
              <YAxis tick={{ fontSize: 10 }} allowDecimals={false} axisLine={false} tickLine={false} />
              <Tooltip contentStyle={tooltipStyle} />
              <Legend wrapperStyle={{ fontSize: 10 }} iconType="circle" />
              <Bar dataKey="labo" fill="hsl(234,85%,60%)" radius={[0, 0, 0, 0]} name="Lab" stackId="h" />
              <Bar dataKey="poly" fill="hsl(174,62%,47%)" radius={[0, 0, 0, 0]} name="Discussion" stackId="h" />
              <Bar dataKey="jardin" fill="hsl(142,64%,43%)" radius={[0, 0, 0, 0]} name="Reading" stackId="h" />
              <Bar dataKey="center" fill="hsl(214,88%,40%)" radius={[3, 3, 0, 0]} name="Center" stackId="h" />
              <Line type="monotone" dataKey="outs" stroke="hsl(0,72%,55%)" strokeWidth={2} dot={{ r: 2 }} name="Check-outs" />
            </BarChart>
          </ResponsiveContainer>
        </div>

        <div className="stat-card">
          <div className="mb-4">
            <h3 className="text-sm font-semibold text-foreground">Distribution by space</h3>
            <p className="text-[11px] text-muted-foreground">Share of all check-ins</p>
          </div>
          <ResponsiveContainer width="100%" height={200}>
            <PieChart>
              <Pie data={roomDistribution} cx="50%" cy="50%" innerRadius={45} outerRadius={75} dataKey="value" paddingAngle={2} label={({ name, percent }) => `${name} ${(percent * 100).toFixed(0)}%`} strokeWidth={0}>
                <Cell fill="hsl(234,85%,60%)" />
                <Cell fill="hsl(174,62%,47%)" />
                <Cell fill="hsl(142,64%,43%)" />
              </Pie>
              <Tooltip contentStyle={tooltipStyle} formatter={(v: number, n) => [`${v} check-ins`, n]} />
            </PieChart>
          </ResponsiveContainer>
          <div className="mt-2 space-y-1 text-[11px]">
            {roomDistribution.map((r, i) => {
              const tot = roomDistribution.reduce((s, x) => s + x.value, 0) || 1;
              return (
                <div key={r.name} className="flex items-center justify-between">
                  <span className="flex items-center gap-1.5">
                    <span className="h-2 w-2 rounded-full" style={{ background: ["hsl(234,85%,60%)","hsl(174,62%,47%)","hsl(142,64%,43%)"][i] }} />
                    {r.name}
                  </span>
                  <span className="text-muted-foreground"><b className="text-foreground">{r.value}</b> · {Math.round((r.value / tot) * 100)}%</span>
                </div>
              );
            })}
          </div>
        </div>

        <div className="stat-card">
          <div className="mb-4">
            <h3 className="text-sm font-semibold text-foreground">Distribution by gender</h3>
            <p className="text-[11px] text-muted-foreground">Of unique visitors · {uniqueVisitors}</p>
          </div>
          <ResponsiveContainer width="100%" height={200}>
            <PieChart>
              <Pie data={genderData} cx="50%" cy="50%" innerRadius={45} outerRadius={75} dataKey="value" paddingAngle={2} label={({ name, percent }) => `${name} ${(percent * 100).toFixed(0)}%`} strokeWidth={0}>
                {genderData.map((_, i) => (
                  <Cell key={i} fill={COLORS[i % COLORS.length]} />
                ))}
              </Pie>
              <Tooltip contentStyle={tooltipStyle} formatter={(v: number, n) => [`${v} members`, n]} />
            </PieChart>
          </ResponsiveContainer>
          <div className="mt-2 space-y-1 text-[11px]">
            {genderData.map((g, i) => {
              const tot = genderData.reduce((s, x) => s + x.value, 0) || 1;
              return (
                <div key={g.name} className="flex items-center justify-between">
                  <span className="flex items-center gap-1.5">
                    <span className="h-2 w-2 rounded-full" style={{ background: COLORS[i % COLORS.length] }} />
                    {g.name}
                  </span>
                  <span className="text-muted-foreground"><b className="text-foreground">{g.value}</b> · {Math.round((g.value / tot) * 100)}%</span>
                </div>
              );
            })}
          </div>
        </div>
      </div>

      {/* Charts row 3 */}
      <div className="grid gap-5 lg:grid-cols-2">
        <div className="stat-card">
          <div className="mb-4 flex items-start justify-between gap-3">
            <div>
              <h3 className="text-sm font-semibold text-foreground">Most frequent visitors</h3>
              <p className="text-[11px] text-muted-foreground">Top {topVisitors.length} · click to view their visits</p>
            </div>
          </div>
          <div className="space-y-2.5 max-h-72 overflow-y-auto">
            {topVisitors.map((v, i) => {
              const vid = Object.entries(visitorCount).sort((a, b) => b[1] - a[1])[i]?.[0];
              return (
                <button
                  key={v.name}
                  type="button"
                  onClick={() => vid && openList(v.name, visitsToItems(checkIns.filter((c) => c.visitor_id === vid)), `${v.count} check-ins · ${periodLabel}`)}
                  className="flex w-full items-center gap-3 rounded-lg p-1.5 text-left transition-colors hover:bg-muted/50"
                >
                  <span className="flex h-7 w-7 items-center justify-center rounded-lg text-xs font-bold text-primary-foreground" style={{ background: "var(--gradient-primary)" }}>
                    {i + 1}
                  </span>
                  <span className="flex-1 text-sm text-foreground font-medium truncate">{v.name}</span>
                  <div className="flex items-center gap-2">
                    <div className="h-1.5 rounded-full bg-primary/20" style={{ width: `${Math.max(20, (v.count / (topVisitors[0]?.count || 1)) * 80)}px` }}>
                      <div className="h-full rounded-full bg-primary" style={{ width: "100%" }} />
                    </div>
                    <span className="rounded-full bg-primary/10 px-2.5 py-0.5 text-xs font-bold text-primary">{v.count}</span>
                  </div>
                </button>
              );
            })}
            {topVisitors.length === 0 && <p className="text-sm text-muted-foreground">No data available.</p>}
          </div>
        </div>

        <div className="stat-card">
          <div className="mb-4">
            <h3 className="text-sm font-semibold text-foreground">By occupation</h3>
            <p className="text-[11px] text-muted-foreground">Top {occupationData.length} occupations · unique members</p>
          </div>
          <ResponsiveContainer width="100%" height={240}>
            <BarChart data={occupationData} layout="vertical" margin={{ top: 5, right: 30, left: 0, bottom: 0 }}>
              <CartesianGrid strokeDasharray="3 3" stroke="hsl(var(--border))" horizontal={false} />
              <XAxis type="number" tick={{ fontSize: 10 }} axisLine={false} tickLine={false} allowDecimals={false} />
              <YAxis type="category" dataKey="name" tick={{ fontSize: 10 }} width={100} axisLine={false} tickLine={false} />
              <Tooltip contentStyle={tooltipStyle} />
              <Bar dataKey="value" fill="hsl(234,85%,60%)" radius={[0, 6, 6, 0]} name="Members">
                <LabelList dataKey="value" position="right" style={{ fontSize: 10, fill: "hsl(var(--muted-foreground))" }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        </div>
      </div>

      {/* Neighborhood + Age */}
      <div className="grid gap-5 lg:grid-cols-2">
        <div className="stat-card">
          <div className="mb-4">
            <h3 className="text-sm font-semibold text-foreground">Visitor origin (neighborhoods)</h3>
            <p className="text-[11px] text-muted-foreground">Top {neighborhoodData.length} neighborhoods · unique visitors</p>
          </div>
          <ResponsiveContainer width="100%" height={220}>
            <BarChart data={neighborhoodData} margin={{ top: 15, right: 10, left: -15, bottom: 0 }}>
              <CartesianGrid strokeDasharray="3 3" stroke="hsl(var(--border))" vertical={false} />
              <XAxis dataKey="name" tick={{ fontSize: 10 }} axisLine={false} tickLine={false} />
              <YAxis tick={{ fontSize: 10 }} allowDecimals={false} axisLine={false} tickLine={false} />
              <Tooltip contentStyle={tooltipStyle} />
              <Bar dataKey="value" fill="hsl(174,62%,47%)" radius={[6, 6, 0, 0]} name="Visitors">
                <LabelList dataKey="value" position="top" style={{ fontSize: 10, fill: "hsl(var(--muted-foreground))" }} />
              </Bar>
            </BarChart>
          </ResponsiveContainer>
        </div>

        <div className="stat-card">
          <div className="mb-4 flex items-start justify-between gap-3">
            <div>
              <h3 className="text-sm font-semibold text-foreground">Attendance by age</h3>
              <p className="text-[11px] text-muted-foreground">{ageData.reduce((s, a) => s + a.value, 0)} visitors with DOB</p>
            </div>
          </div>
          {ageData.length > 0 ? (
            <ResponsiveContainer width="100%" height={220}>
              <BarChart data={ageData} margin={{ top: 15, right: 10, left: -15, bottom: 0 }}>
                <CartesianGrid strokeDasharray="3 3" stroke="hsl(var(--border))" vertical={false} />
                <XAxis dataKey="name" tick={{ fontSize: 10 }} axisLine={false} tickLine={false} />
                <YAxis tick={{ fontSize: 10 }} allowDecimals={false} axisLine={false} tickLine={false} />
                <Tooltip contentStyle={tooltipStyle} />
                <Bar dataKey="value" fill="hsl(280,65%,55%)" radius={[6, 6, 0, 0]} name="Visitors">
                  <LabelList dataKey="value" position="top" style={{ fontSize: 10, fill: "hsl(var(--muted-foreground))" }} />
                </Bar>
              </BarChart>
            </ResponsiveContainer>
          ) : (
            <p className="text-sm text-muted-foreground italic py-8 text-center">No date of birth recorded for this period.</p>
          )}
        </div>
      </div>


      <VisitorListDialog
        open={!!listDialog}
        onOpenChange={(open) => !open && setListDialog(null)}
        title={listDialog?.title || ""}
        description={listDialog?.description}
        items={listDialog?.items || []}
      />
    </div>
  );
}

function KpiCard({ icon: Icon, label, value, change, period, subtitle, onClick }: {
  icon: React.ElementType; label: string; value: string | number;
  change?: number; period?: Period; subtitle?: string; onClick?: () => void;
}) {
  const showChange = change !== undefined && period !== "all";
  const isUp = (change ?? 0) >= 0;
  const inner = (
    <>
      <div className="mb-3 flex items-center gap-3">
        <div className="flex h-10 w-10 items-center justify-center rounded-xl bg-primary/10">
          <Icon className="h-5 w-5 text-primary" />
        </div>
        {showChange && (
          <span className={`ml-auto flex items-center gap-0.5 rounded-full px-2 py-0.5 text-[10px] font-semibold ${
            isUp ? "bg-green-500/10 text-green-600" : "bg-red-500/10 text-red-500"
          }`}>
            {isUp ? <ArrowUpRight className="h-3 w-3" /> : <ArrowDownRight className="h-3 w-3" />}
            {Math.abs(change!)}%
          </span>
        )}
      </div>
      <p className="text-2xl font-bold text-foreground">{value}</p>
      <p className="mt-1 text-xs text-muted-foreground">{label}</p>
      {subtitle && <p className="text-[10px] text-muted-foreground">{subtitle}</p>}
    </>
  );
  if (onClick) {
    return (
      <button type="button" onClick={onClick} className="stat-card text-left w-full transition-transform hover:-translate-y-0.5 hover:shadow-lg cursor-pointer">
        {inner}
      </button>
    );
  }
  return <div className="stat-card">{inner}</div>;
}

function RoomStat({ icon: Icon, label, value, color, onClick }: { icon: React.ElementType; label: string; value: number; color: string; onClick?: () => void }) {
  const colorClass = color === "accent" ? "text-accent" : color === "garden" ? "text-green-600" : "text-primary";
  const bgClass = color === "accent" ? "bg-accent/10" : color === "garden" ? "bg-green-500/10" : "bg-primary/10";
  const inner = (
    <>
      <div className={`mx-auto mb-2 flex h-10 w-10 items-center justify-center rounded-xl ${bgClass}`}>
        <Icon className={`h-5 w-5 ${colorClass}`} />
      </div>
      <p className="text-2xl font-bold text-foreground">{value}</p>
      <p className="text-xs text-muted-foreground">{label}</p>
    </>
  );
  if (onClick) {
    return (
      <button type="button" onClick={onClick} className="stat-card text-center w-full transition-transform hover:-translate-y-0.5 hover:shadow-lg cursor-pointer">
        {inner}
      </button>
    );
  }
  return <div className="stat-card text-center">{inner}</div>;
}

