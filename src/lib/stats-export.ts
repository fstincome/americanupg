import * as XLSX from "xlsx";
import { supabase } from "@/integrations/supabase/client";
import { ROOM_LABELS } from "@/lib/supabase-store";
import type { Visit } from "@/lib/supabase-store";

async function all<T = any>(table: string): Promise<T[]> {
  const out: T[] = [];
  for (let from = 0; ; from += 1000) {
    const { data, error } = await (supabase.from(table as any) as any).select("*").range(from, from + 999);
    if (error) throw error;
    out.push(...(data ?? []));
    if (!data || data.length < 1000) break;
  }
  return out;
}

const fmt = (d?: string | null) => (d ? new Date(d).toLocaleString("en-US") : "");

export async function exportStatisticsExcel(visits: Visit[], periodLabel: string) {
  const [visitors, programs, subs, participants, sessions, attendance] = await Promise.all([
    all("visitors"), all("programs"), all("sub_programs"), all("program_participants"),
    all("program_sessions"), all("program_attendance"),
  ]);
  const progName = new Map(programs.map((p: any) => [p.id, p.name]));
  const subName = new Map(subs.map((s: any) => [s.id, s.name]));
  const sessDate = new Map(sessions.map((s: any) => [s.id, s.session_date]));
  const partById = new Map(participants.map((p: any) => [p.id, p]));
  const vName = new Map(visitors.map((v: any) => [v.visitor_id, v.full_name]));
  const norm = (s?: string | null) => (s || "").trim().toLowerCase();
  const progsFor = (v: any) =>
    participants.filter((p: any) => norm(p.full_name) === norm(v.full_name) || (v.phone && p.phone === v.phone))
      .map((p: any) => `${progName.get(p.program_id) ?? ""} (${p.role === "mentor" ? "Mentor" : "Student"})`).join("; ");

  const visitCount = new Map<string, number>();
  visits.filter((v) => v.action === "check_in").forEach((v) => visitCount.set(v.visitor_id, (visitCount.get(v.visitor_id) ?? 0) + 1));

  const membersSheet = visitors.map((v: any) => ({
    "Member ID": v.visitor_id, "Full name": v.full_name, Gender: v.gender, "Date of birth": v.date_of_birth ?? "",
    "Age group": v.age_group ?? "", Phone: v.phone, Email: v.email ?? "", Neighborhood: v.neighborhood,
    Occupation: v.occupation, Institution: v.institution ?? "", "Member type": v.member_type,
    "Membership status": v.membership_status, "Membership start": v.membership_start_date ?? "",
    "Membership end": v.membership_end_date ?? "", "Registered on": v.registration_date,
    [`Check-ins (${periodLabel})`]: visitCount.get(v.visitor_id) ?? 0, Programs: progsFor(v),
  }));

  const visitsSheet = visits.slice().sort((a, b) => b.timestamp.localeCompare(a.timestamp)).map((v) => ({
    "Member ID": v.visitor_id, "Full name": vName.get(v.visitor_id) ?? "", Location: (ROOM_LABELS as any)[v.room] ?? v.room,
    Action: v.action === "check_in" ? "Check-in" : "Check-out", "Date & time": fmt(v.timestamp),
  }));

  const programsSheet = programs.map((p: any) => ({
    Program: p.name, Description: p.description ?? "", "Start date": p.start_date ?? "", "End date": p.end_date ?? "",
    Participants: participants.filter((x: any) => x.program_id === p.id).length,
    Sessions: sessions.filter((s: any) => s.program_id === p.id).length,
  }));

  const partSheet = participants.map((p: any) => {
    const att = attendance.filter((a: any) => a.participant_id === p.id);
    const present = att.filter((a: any) => a.status === "present").length;
    return {
      Code: p.participant_code, "Full name": p.full_name, Program: progName.get(p.program_id) ?? "",
      "Sub-program": p.sub_program_id ? subName.get(p.sub_program_id) ?? "" : "", Role: p.role === "mentor" ? "Mentor" : "Student",
      Gender: p.gender ?? "", "Date of birth": p.date_of_birth ?? "", Phone: p.phone ?? "", Email: p.email ?? "",
      Neighborhood: p.neighborhood ?? "", Occupation: p.occupation ?? "", Institution: p.institution ?? "",
      Sessions: att.length, Present: present, Absent: att.filter((a: any) => a.status === "absent").length,
      "Attendance rate": att.length ? `${Math.round((present / att.length) * 100)}%` : "",
    };
  });

  const attSheet = attendance.map((a: any) => {
    const p: any = partById.get(a.participant_id);
    return {
      Participant: p?.full_name ?? "", Code: p?.participant_code ?? "", Program: p ? progName.get(p.program_id) ?? "" : "",
      "Session date": sessDate.get(a.session_id) ?? "", Status: a.status === "en_attente" ? "Waiting" : a.status === "present" ? "Present" : "Absent",
      Room: a.room ? (ROOM_LABELS as any)[a.room] ?? a.room : "", "Marked at": fmt(a.marked_at),
    };
  });

  const ci = visits.filter((v) => v.action === "check_in");
  const summary = [
    { Metric: "Period", Value: periodLabel },
    { Metric: "Exported at", Value: new Date().toLocaleString("en-US") },
    { Metric: "Registered members", Value: visitors.length },
    { Metric: "Check-ins", Value: ci.length },
    { Metric: "Check-outs", Value: visits.length - ci.length },
    { Metric: "Unique visitors", Value: new Set(ci.map((v) => v.visitor_id)).size },
    { Metric: "Programs", Value: programs.length },
    { Metric: "Program participants", Value: participants.length },
  ];

  const wb = XLSX.utils.book_new();
  const add = (rows: any[], name: string) => {
    const ws = XLSX.utils.json_to_sheet(rows.length ? rows : [{ Info: "No data" }]);
    const keys = Object.keys(rows[0] ?? { Info: 1 });
    ws["!cols"] = keys.map((k) => ({ wch: Math.min(40, Math.max(k.length, ...rows.map((r) => String(r[k] ?? "").length)) + 2) }));
    XLSX.utils.book_append_sheet(wb, ws, name);
  };
  add(summary, "Summary"); add(membersSheet, "Members"); add(visitsSheet, "Visits");
  add(programsSheet, "Programs"); add(partSheet, "Participants"); add(attSheet, "Program Attendance");
  XLSX.writeFile(wb, `american-corner-statistics-${new Date().toISOString().slice(0, 10)}.xlsx`);
}
