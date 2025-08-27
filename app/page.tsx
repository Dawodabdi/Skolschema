"use client";
import React, { useEffect, useMemo, useRef, useState } from "react";
import { saveAs } from "file-saver";
import * as XLSX from "xlsx-js-style";
import { createEvents } from "ics";
import {
  AlignmentType,
  Document,
  Packer,
  Paragraph,
  Table,
  TableCell,
  TableRow,
  TextRun,
  WidthType,
  ShadingType,
} from "docx";

/* ========= Typer ========= */
type Block = { start: string; end: string; subject: string; teacher: string };

/* ========= Hjälp ========= */
const pad = (n: number) => String(n).padStart(2, "0");
const toMinutes = (t: string) => { const [h, m] = t.split(":").map(Number); return h * 60 + m; };
const fromMinutes = (m: number) => `${pad(Math.floor(m / 60))}:${pad(m % 60)}`;
const minutesDiff = (a: string, b: string) => toMinutes(b) - toMinutes(a);
const svWeekday = (d: Date) =>
  d.toLocaleDateString("sv-SE", { weekday: "long" }).replace(/^\w/, c => c.toUpperCase());
const shortLabel = (iso: string) => {
  const d = new Date(iso);
  return `${svWeekday(d)} ${d.getDate()}/${d.getMonth() + 1}`;
};
const iso = (y: number, m: number, d: number) => `${y}-${pad(m)}-${pad(d)}`;
const parseISO = (isoStr: string) => {
  const [Y, M, D] = isoStr.split("-").map(Number);
  return new Date(Y, M - 1, D);
};
const hex = (c: string) => c.replace("#", "").toUpperCase();

/* ========= Färger ========= */
const SUBJECT_COLORS: Record<string, string> = {
  Svenska: "#FFF200",
  Matematik: "#006666",
  Biologi: "#92D050",
  Fysik: "#A9D18E",
  Kemi: "#C5E0B4",
  SO: "#2E75B6",
  Bild: "#FFC000",
  Idrott: "#FF6B6B",
  Slöjd: "#E59999",
  Engelska: "#D9D9D9",
  Teknik: "#9BC2E6",
  Musik: "#8064A2",
  Rast: "#E5E7EB",
};

/* ========= Default-data =========
   Vi börjar med veckan 25–29 aug 2025, men användaren kan välja andra datum i kalendern. */
const DEFAULT_DATES = [
  "2025-08-25",
  "2025-08-26",
  "2025-08-27",
  "2025-08-28",
  "2025-08-29",
];

const DEFAULT_DATA: Record<string, Block[]> = {
  "2025-08-25": [
    { start: "08:00", end: "09:00", subject: "Svenska", teacher: "SAEL" },
    { start: "09:20", end: "10:05", subject: "Biologi", teacher: "MABL" },
    { start: "10:05", end: "11:00", subject: "Matematik", teacher: "SAEL" },
    { start: "11:00", end: "12:00", subject: "Slöjd", teacher: "" },
    { start: "13:10", end: "13:20", subject: "Engelska", teacher: "EMSI" },
    { start: "14:05", end: "14:50", subject: "Svenska", teacher: "MESE" },
  ],
  "2025-08-26": [
    { start: "08:00", end: "09:00", subject: "Matematik", teacher: "SAEL" },
    { start: "09:00", end: "10:00", subject: "Fysik", teacher: "MABL" },
    { start: "10:00", end: "11:00", subject: "Svenska", teacher: "SAEL" },
    { start: "12:00", end: "12:50", subject: "Engelska", teacher: "EMSI" },
    { start: "12:50", end: "13:40", subject: "Idrott", teacher: "JOCL" },
  ],
  "2025-08-27": [
    { start: "08:00", end: "08:50", subject: "Idrott", teacher: "JOCL" },
    { start: "09:05", end: "09:55", subject: "Svenska", teacher: "SAEL" },
    { start: "10:00", end: "10:45", subject: "Teknik", teacher: "HEGU" },
    { start: "10:45", end: "11:15", subject: "SO", teacher: "RE" },
    { start: "11:15", end: "11:50", subject: "Svenska", teacher: "SAEL" },
    { start: "12:00", end: "12:40", subject: "SO", teacher: "HI SAEL" },
    { start: "13:05", end: "14:00", subject: "Matematik", teacher: "SAEL" },
  ],
  "2025-08-28": [
    { start: "08:00", end: "08:40", subject: "Musik", teacher: "HAAL" },
    { start: "08:40", end: "09:00", subject: "Svenska", teacher: "SAEL" },
    { start: "09:20", end: "10:00", subject: "Svenska", teacher: "SAEL" },
    { start: "10:00", end: "10:45", subject: "SO", teacher: "RE" },
    { start: "10:45", end: "11:00", subject: "Svenska", teacher: "SAEL" },
    { start: "11:00", end: "11:45", subject: "Engelska", teacher: "EMSI" },
    { start: "12:55", end: "13:10", subject: "Svenska", teacher: "MABL" },
    { start: "13:15", end: "14:00", subject: "Bild", teacher: "SYJO" },
  ],
  "2025-08-29": [
    { start: "08:00", end: "09:00", subject: "Matematik", teacher: "SAEL" },
    { start: "09:00", end: "10:00", subject: "SO", teacher: "GE SAEL" },
    { start: "10:15", end: "11:00", subject: "Svenska", teacher: "SAEL" },
    { start: "12:45", end: "13:15", subject: "Kemi", teacher: "MABL" },
    { start: "13:15", end: "13:30", subject: "SO", teacher: "SH SAEL" },
  ],
};

const LEFT_W = 90, ROW_H = 28, ROW_BORDER = 1;
const LS_KEY = "schemaData_DATES_V1";

/* ========== Huvudkomponent ========== */
export default function Page() {
  // Schema-data per datum (ISO "YYYY-MM-DD")
  const [data, setData] = useState<Record<string, Block[]>>(DEFAULT_DATA);
  // Valda datum (kolumnerna i schemat)
  const [selectedDates, setSelectedDates] = useState<string[]>(DEFAULT_DATES);

  // Dagparametrar
  const [dayStart, setDayStart] = useState("08:00");
  const [dayEnd, setDayEnd] = useState("15:00");
  const [step, setStep] = useState<number>(10);
  const [snap, setSnap] = useState<boolean>(true);

  // Formulär för att lägga till block
  const [start, setStart] = useState("08:00");
  const [end, setEnd] = useState("09:00");
  const [subject, setSubject] = useState("Svenska");
  const [teacher, setTeacher] = useState("SAEL");

  // Metadata
  const [schemaTyp, setSchemaTyp] = useState<"Vecka" | "Månad" | "År">("Vecka");
  const [lasar, setLasar] = useState("2025/2026");
  const [stad, setStad] = useState("Borås");
  const [skola, setSkola] = useState("Erikslundskolan F-6");
  const [klass, setKlass] = useState("5A");
  const [ansvarig, setAnsvarig] = useState("Sarah Eliassy");

  // UI: kalender/preview
  const [showPreview, setShowPreview] = useState(false);
  const [calendarMonth, setCalendarMonth] = useState<number>(8); // 1-12 (start: aug)
  const [calendarYear, setCalendarYear] = useState<number>(2025);

  // Persistera
  useEffect(() => {
    const raw = localStorage.getItem(LS_KEY);
    if (raw) {
      const parsed = JSON.parse(raw);
      if (parsed.data) setData(parsed.data);
      if (parsed.selectedDates) setSelectedDates(parsed.selectedDates);
      if (parsed.dayStart) setDayStart(parsed.dayStart);
      if (parsed.dayEnd) setDayEnd(parsed.dayEnd);
      if (parsed.step) setStep(parsed.step);
    }
  }, []);
  useEffect(() => {
    localStorage.setItem(
      LS_KEY,
      JSON.stringify({ data, selectedDates, dayStart, dayEnd, step })
    );
  }, [data, selectedDates, dayStart, dayEnd, step]);

  /* ======= Tidslista (vänster) ======= */
  const times = useMemo(() => {
    const out: string[] = [];
    for (let m = toMinutes(dayStart); m <= toMinutes(dayEnd); m += step) {
      out.push(`${pad(Math.floor(m / 60))}:${pad(m % 60)}`);
    }
    return out;
  }, [dayStart, dayEnd, step]);
  const pxPerMinute = ROW_H / step;
  const totalHeight = minutesDiff(dayStart, dayEnd) * pxPerMinute;

  /* ======= Hjälp ======= */
  const overlaps = (a: Block, b: Block) => {
    const as = toMinutes(a.start), ae = toMinutes(a.end);
    const bs = toMinutes(b.start), be = toMinutes(b.end);
    return as < be && bs < ae;
  };
  const clamp = (m: number) => Math.min(toMinutes(dayEnd), Math.max(toMinutes(dayStart), m));
  const snapMaybe = (m: number) => snap
    ? (() => { const base = toMinutes(dayStart); return clamp(Math.round((m - base) / step) * step + base); })()
    : clamp(m);

  /* ======= Lägg till block på valda datum ======= */
  const addBlock = (asSubject?: string) => {
    const subj = asSubject ?? subject;
    if (toMinutes(end) <= toMinutes(start)) return alert("Slut måste vara efter start.");
    const nb: Block = { start, end, subject: subj, teacher: subj === "Rast" ? "" : teacher };
    setData(prev => {
      const next = { ...prev };
      for (const d of selectedDates) {
        const dayList = next[d] || [];
        if (dayList.some(b => overlaps(nb, b))) continue;
        next[d] = [...dayList, nb].sort((a, b) => toMinutes(a.start) - toMinutes(b.start));
      }
      return next;
    });
  };

  const deleteBlock = (isoDate: string, idx: number) => {
    setData(prev => {
      const next = { ...prev };
      next[isoDate] = (next[isoDate] || []).filter((_, i) => i !== idx);
      return next;
    });
  };

  /* ======= Drag & Drop mellan datum + valfri tid vid släpp ======= */
  const dragRef = useRef<{ isoDate: string; idx: number; duration: number } | null>(null);
  const colRefs = useRef<Record<string, HTMLDivElement | null>>({});

  const onDragStart = (isoDate: string, idx: number) => {
    const b = (data[isoDate] || [])[idx];
    dragRef.current = { isoDate, idx, duration: toMinutes(b.end) - toMinutes(b.start) };
  };
  const getRelY = (col: HTMLDivElement, clientY: number) => {
    const rect = col.getBoundingClientRect();
    return clientY - rect.top;
  };
  const onDropToDate = (targetISO: string, e?: React.DragEvent) => {
    const info = dragRef.current; if (!info) return;
    const col = colRefs.current[targetISO]; if (!col) return;

    let relY = 0;
    if (e) relY = getRelY(col, e.clientY);

    let proposedStart = toMinutes(dayStart) + Math.round(relY / pxPerMinute);
    proposedStart = snapMaybe(proposedStart);
    let newStart = proposedStart;
    let newEnd = newStart + info.duration;
    if (newEnd > toMinutes(dayEnd)) { newEnd = toMinutes(dayEnd); newStart = newEnd - info.duration; }

    setData(prev => {
      const next = { ...prev };
      const item = next[info.isoDate][info.idx];

      if (!e) { newStart = toMinutes(item.start); newEnd = toMinutes(item.end); }

      const moved: Block = { ...item, start: fromMinutes(newStart), end: fromMinutes(newEnd) };
      const conflict = (next[targetISO] || []).some(b => overlaps(moved, b));
      if (conflict) return prev;

      next[info.isoDate] = next[info.isoDate].filter((_, i) => i !== info.idx);
      next[targetISO] = [...(next[targetISO] || []), moved]
        .sort((a, b) => toMinutes(a.start) - toMinutes(b.start));
      return next;
    });
    dragRef.current = null;
  };

  /* ======= Flytta/Resiza inom datum (musdrag) ======= */
  type DragMode =
    | null
    | { kind: "move" | "resizeStart" | "resizeEnd"; isoDate: string; idx: number; startY: number; origStart: number; origEnd: number; grabOffset?: number; };
  const [drag, setDrag] = useState<DragMode>(null);

  const onMouseDownMove = (e: React.MouseEvent, isoDate: string, idx: number) => {
    e.preventDefault();
    const b = (data[isoDate] || [])[idx];
    const col = colRefs.current[isoDate]; if (!col) return;
    const rect = col.getBoundingClientRect();
    const y = e.clientY - rect.top;
    const grabOffset = y - (minutesDiff(dayStart, b.start) * pxPerMinute);
    setDrag({ kind: "move", isoDate, idx, startY: e.clientY, origStart: toMinutes(b.start), origEnd: toMinutes(b.end), grabOffset });
  };
  const onMouseDownResizeStart = (e: React.MouseEvent, isoDate: string, idx: number) => {
    e.preventDefault();
    const b = (data[isoDate] || [])[idx];
    setDrag({ kind: "resizeStart", isoDate, idx, startY: e.clientY, origStart: toMinutes(b.start), origEnd: toMinutes(b.end) });
  };
  const onMouseDownResizeEnd = (e: React.MouseEvent, isoDate: string, idx: number) => {
    e.preventDefault();
    const b = (data[isoDate] || [])[idx];
    setDrag({ kind: "resizeEnd", isoDate, idx, startY: e.clientY, origStart: toMinutes(b.start), origEnd: toMinutes(b.end) });
  };

  useEffect(() => {
    const onMove = (e: MouseEvent) => {
      if (!drag) return;
      setData(prev => {
        const next = { ...prev };
        const arr = [...(next[drag.isoDate] || [])];
        const b = { ...arr[drag.idx] };
        const dur = drag.origEnd - drag.origStart;

        if (drag.kind === "move") {
          const col = colRefs.current[drag.isoDate]; if (!col) return prev;
          const rect = col.getBoundingClientRect();
          const yRel = e.clientY - rect.top - (drag.grabOffset ?? 0);
          let newStart = toMinutes(dayStart) + Math.round(yRel / pxPerMinute);
          newStart = snapMaybe(newStart);
          let newEnd = newStart + dur;
          if (newEnd > toMinutes(dayEnd)) { newEnd = toMinutes(dayEnd); newStart = newEnd - dur; }
          b.start = fromMinutes(newStart); b.end = fromMinutes(newEnd);
        } else if (drag.kind === "resizeStart") {
          let ns = drag.origStart + Math.round((e.clientY - drag.startY) / pxPerMinute);
          ns = snapMaybe(ns);
          ns = Math.min(ns, drag.origEnd - (snap ? step : 1));
          b.start = fromMinutes(ns);
        } else if (drag.kind === "resizeEnd") {
          let ne = drag.origEnd + Math.round((e.clientY - drag.startY) / pxPerMinute);
          ne = snapMaybe(ne);
          ne = Math.max(ne, drag.origStart + (snap ? step : 1));
          b.end = fromMinutes(ne);
        }

        arr[drag.idx] = b;
        next[drag.isoDate] = arr;
        return next;
      });
    };
    const onUp = () => {
      if (!drag) return;
      setData(prev => {
        const next = { ...prev };
        const arr = [...(next[drag.isoDate] || [])];
        const b = arr[drag.idx];
        const others = arr.filter((_, i) => i !== drag.idx);
        if (others.some(x => overlaps(b, x))) {
          arr[drag.idx] = { ...b, start: fromMinutes(drag.origStart), end: fromMinutes(drag.origEnd) };
        }
        next[drag.isoDate] = arr.sort((a, b) => toMinutes(a.start) - toMinutes(b.start));
        return next;
      });
      setDrag(null);
    };
    window.addEventListener("mousemove", onMove);
    window.addEventListener("mouseup", onUp);
    return () => {
      window.removeEventListener("mousemove", onMove);
      window.removeEventListener("mouseup", onUp);
    };
  }, [drag, pxPerMinute, step, snap, dayStart, dayEnd]);

  /* ======= Export: ICS ======= */
  const exportICS = () => {
    const events = selectedDates.flatMap((isoDate) => {
      const d = parseISO(isoDate);
      const Y = d.getFullYear(), M = d.getMonth() + 1, D = d.getDate();
      return (data[isoDate] || []).map((b) => ({
        title: `${skola} – ${klass}: ${b.subject}${b.teacher ? " (" + b.teacher + ")" : ""}`,
        start: [Y, M, D, parseInt(b.start.slice(0, 2)), parseInt(b.start.slice(3))],
        end: [Y, M, D, parseInt(b.end.slice(0, 2)), parseInt(b.end.slice(3))],
        description: `${schemaTyp} ${lasar} – ${stad}\nAnsvarig: ${ansvarig}`,
      }));
    });
    createEvents(events, (err, val) => {
      if (!err && val) saveAs(new Blob([val]), `${skola}_${klass}_schema.ics`);
    });
  };

  /* ======= Export: Excel (med färger + metadata) ======= */
  const exportXLSX = () => {
    const wb = XLSX.utils.book_new();

    // AOA: metadata + header + tid + tomma celler
    const metaRows = [
      [`Schema-typ: ${schemaTyp}`, `Läsår: ${lasar}`, `Stad: ${stad}`, `Skola: ${skola}`, `Klass: ${klass}`, `Ansvarig: ${ansvarig}`],
      [],
    ];
    const header = ["Tid", ...selectedDates.map(d => shortLabel(d))];
    const timeRows = times.map(t => [t, ...Array(selectedDates.length).fill("")]);
    const aoa: any[][] = [...metaRows, header, ...timeRows];

    const ws = XLSX.utils.aoa_to_sheet(aoa);

    (ws["!cols"] as any) = [{ wch: 18 }, ...Array.from({ length: selectedDates.length }, () => ({ wch: 28 }))];

    const totalRows = aoa.length;
    (ws["!rows"] as any) = Array.from({ length: totalRows }, (_, i) => {
      if (i === 0) return { hpt: 20 };
      if (i === 1) return { hpt: 6 };
      if (i === 2) return { hpt: 22 };
      return { hpt: ROW_H * 0.75 };
    });

    const border = {
      top: { style: "thin", color: { rgb: "999999" } },
      left: { style: "thin", color: { rgb: "999999" } },
      right: { style: "thin", color: { rgb: "999999" } },
      bottom: { style: "thin", color: { rgb: "999999" } },
    };

    // Style meta + header
    for (let c = 0; c < header.length; c++) {
      const addrMeta = XLSX.utils.encode_cell({ r: 0, c });
      ws[addrMeta] = ws[addrMeta] || { v: "" };
      (ws as any)[addrMeta].s = { font: { bold: true }, alignment: { vertical: "center" } };

      const addrHdr = XLSX.utils.encode_cell({ r: 2, c });
      ws[addrHdr] = ws[addrHdr] || { v: "" };
      (ws as any)[addrHdr].s = {
        border,
        alignment: { vertical: "center", horizontal: "center" },
        font: { bold: true },
        fill: { fgColor: { rgb: "F3F4F6" } },
      };
    }

    // Grid under header
    for (let r = 3; r < totalRows; r++) {
      for (let c = 0; c < header.length; c++) {
        const a = XLSX.utils.encode_cell({ r, c });
        ws[a] = ws[a] || { v: "" };
        (ws as any)[a].s = {
          border,
          alignment: { vertical: "center", horizontal: "center", wrapText: true },
          font: { name: "Calibri", sz: 11 },
        };
      }
    }

    // Merges + färg
    const merges: XLSX.Range[] = [];
    const excelStartRow = 3; // första tidsraden
    selectedDates.forEach((isoDate, dateIdx) => {
      (data[isoDate] || []).forEach((b) => {
        const r1 = excelStartRow + Math.round((toMinutes(b.start) - toMinutes(dayStart)) / step);
        const r2 = excelStartRow + Math.round((toMinutes(b.end) - toMinutes(dayStart)) / step) - 1;
        const c = 1 + dateIdx;
        merges.push({ s: { r: r1, c }, e: { r: r2, c } });
        const addr = XLSX.utils.encode_cell({ r: r1, c });
        const color = hex(SUBJECT_COLORS[b.subject] || "#EEEEEE");
        ws[addr] = {
          t: "s",
          v: `${b.subject}${b.teacher ? " " + b.teacher : ""}`,
          s: {
            border,
            alignment: { vertical: "center", horizontal: "center", wrapText: true },
            font: { bold: true },
            fill: { fgColor: { rgb: color } },
          } as any,
        };
      });
    });
    (ws["!merges"] as any) = merges;

    XLSX.utils.book_append_sheet(wb, ws, "Schema");
    const buf = XLSX.write(wb, { bookType: "xlsx", type: "array" });
    saveAs(new Blob([buf]), `${skola}_${klass}_schema.xlsx`);
  };

  /* ======= Export: Word (tabeller per datum) ======= */
  const exportDOCX = async () => {
    const doc = new Document({
      sections: [{
        properties: {},
        children: [
          new Paragraph({ children: [new TextRun({ text: "Schema", bold: true, size: 32 })] }),
          new Paragraph({ text: `${skola}, ${stad} – ${klass}` }),
          new Paragraph({ text: `${schemaTyp} ${lasar} – Ansvarig: ${ansvarig}` }),
          new Paragraph({ text: " " }),
          ...selectedDates.flatMap((isoDate) => {
            const rows = (data[isoDate] || []);
            const d = parseISO(isoDate);
            const title = `${svWeekday(d)} ${d.getDate()}/${d.getMonth() + 1}`;
            const header = new TableRow({
              children: ["Start", "Slut", "Ämne", "Lärare"].map(h =>
                new TableCell({
                  children: [new Paragraph({ text: h })],
                  shading: { type: ShadingType.CLEAR, fill: "F3F4F6", color: "auto" },
                })
              )
            });
            const body = rows.map((b) => {
              const color = hex(SUBJECT_COLORS[b.subject] || "#EEEEEE");
              return new TableRow({
                children: [
                  new TableCell({ children: [new Paragraph({ text: b.start })] }),
                  new TableCell({ children: [new Paragraph({ text: b.end })] }),
                  new TableCell({
                    children: [new Paragraph({ text: b.subject })],
                    shading: { type: ShadingType.CLEAR, fill: color, color: "auto" },
                  }),
                  new TableCell({ children: [new Paragraph({ text: b.teacher || "" })] }),
                ],
              });
            });
            const table = new Table({
              width: { size: 100, type: WidthType.PERCENTAGE },
              rows: [header, ...body],
            });
            return [
              new Paragraph({ text: title, spacing: { before: 200, after: 120 }, alignment: AlignmentType.LEFT }),
              table
            ];
          }),
        ],
      }],
    });

    const blob = await Packer.toBlob(doc);
    saveAs(blob, `${skola}_${klass}_schema.docx`);
  };

  /* ======= Datumväljare (kalender) ======= */
  const daysInMonth = new Date(calendarYear, calendarMonth, 0).getDate();
  const firstOfMonth = new Date(calendarYear, calendarMonth - 1, 1);
  const startWeekday = (firstOfMonth.getDay() + 6) % 7; // måndag=0
  const cells: (number | null)[] = Array.from({ length: startWeekday }, () => null)
    .concat(Array.from({ length: daysInMonth }, (_, i) => i + 1));

  const toggleDate = (y: number, m: number, d: number) => {
    const id = iso(y, m, d);
    setSelectedDates(prev => prev.includes(id)
      ? prev.filter(x => x !== id)
      : [...prev, id].sort((a, b) => parseISO(a).getTime() - parseISO(b).getTime()));
    // se till att data-nyckel finns
    setData(prev => ({ ...prev, [id]: prev[id] || [] }));
  };

  /* ======= Grid-props ======= */
  const gridProps = {
    data,
    dates: selectedDates,
    times,
    step,
    dayStart,
    dayEnd,
    pxPerMinute,
    onDropToDate,
    onDragStart,
    onMouseDownMove,
    onMouseDownResizeStart,
    onMouseDownResizeEnd,
    deleteBlock,
    colRefs,
  };

  return (
    <main className="max-w-[1200px] mx-auto p-6 space-y-6">
      <h1 className="text-3xl font-bold">Grundskole-schema – datumkopplad kalender</h1>

      {/* Metadata */}
      <section className="p-4 border rounded-xl bg-gray-50">
        <div className="grid gap-3 sm:grid-cols-6">
          <label className="text-sm">Schema-typ
            <select className="w-full mt-1 border rounded p-2" value={schemaTyp} onChange={e => setSchemaTyp(e.target.value as any)}>
              <option>Vecka</option><option>Månad</option><option>År</option>
            </select>
          </label>
          <label className="text-sm">Läsår
            <input className="w-full mt-1 border rounded p-2" value={lasar} onChange={e => setLasar(e.target.value)} placeholder="2025/2026" />
          </label>
          <label className="text-sm">Stad
            <input className="w-full mt-1 border rounded p-2" value={stad} onChange={e => setStad(e.target.value)} />
          </label>
          <label className="text-sm">Skola
            <input className="w-full mt-1 border rounded p-2" value={skola} onChange={e => setSkola(e.target.value)} />
          </label>
          <label className="text-sm">Klass
            <input className="w-full mt-1 border rounded p-2" value={klass} onChange={e => setKlass(e.target.value)} />
          </label>
          <label className="text-sm">Ansvarig lärare
            <input className="w-full mt-1 border rounded p-2" value={ansvarig} onChange={e => setAnsvarig(e.target.value)} />
          </label>
        </div>
      </section>

      {/* Tider och steg */}
      <section className="p-4 border rounded-xl bg-gray-50">
        <div className="grid gap-3 sm:grid-cols-6">
          <label className="text-sm">Skoldag start
            <input type="time" className="w-full mt-1 border rounded p-2" value={dayStart} onChange={e => setDayStart(e.target.value)} step={300} />
          </label>
          <label className="text-sm">Skoldag slut
            <input type="time" className="w-full mt-1 border rounded p-2" value={dayEnd} onChange={e => setDayEnd(e.target.value)} step={300} />
          </label>
          <label className="text-sm">Tidssteg (vänster)
            <select className="w-full mt-1 border rounded p-2" value={step} onChange={e => setStep(parseInt(e.target.value, 10))}>
              {[5, 10, 15, 20, 30].map(m => <option key={m} value={m}>{m} min</option>)}
            </select>
          </label>
          <label className="text-sm flex items-center gap-2 mt-7">
            <input type="checkbox" checked={snap} onChange={e => setSnap(e.target.checked)} />
            Snappa till steg
          </label>
          <div className="sm:col-span-2 flex items-end">
            <button onClick={() => setShowPreview(true)} className="px-4 py-2 rounded-lg bg-indigo-600 text-white w-full">Förhandsgranskning</button>
          </div>
        </div>
      </section>

      {/* Datumväljare + snabba kontroller */}
      <section className="p-4 border rounded-xl bg-gray-50">
        <div className="flex flex-wrap items-center gap-3 mb-3">
          <div className="font-medium">Välj datum till schemat:</div>
          <div className="flex items-center gap-2">
            <button className="px-2 py-1 border rounded" onClick={() => setCalendarMonth(m => (m > 1 ? m - 1 : 12))}>◀︎</button>
            <div>{new Date(calendarYear, calendarMonth - 1, 1).toLocaleString("sv-SE", { month: "long", year: "numeric" })}</div>
            <button className="px-2 py-1 border rounded" onClick={() => setCalendarMonth(m => (m < 12 ? m + 1 : 1))}>▶︎</button>
          </div>
          <div className="flex items-center gap-2">
            År:
            <input type="number" className="w-24 border rounded p-1" value={calendarYear} onChange={e => setCalendarYear(parseInt(e.target.value || "2025", 10))} />
          </div>
          <div className="ml-auto text-sm">
            <span className="px-2 py-1 bg-yellow-200 rounded">markerad</span> = vald i schemat
          </div>
        </div>

        <div className="grid grid-cols-7 text-xs text-gray-500 mb-1">
          {["M", "T", "O", "T", "F", "L", "S"].map((h, i) => (
            <div key={`${h}-${i}`} className="text-center">{h}</div>
          ))}
        </div>
        <div className="grid grid-cols-7 gap-1 text-sm">
          {cells.map((d, i) => {
            if (!d) return <div key={`empty-${i}`} className="h-8" />;
            const id = iso(calendarYear, calendarMonth, d);
            const active = selectedDates.includes(id);
            return (
              <button
                key={`d-${d}-${i}`}
                onClick={() => toggleDate(calendarYear, calendarMonth, d)}
                className={`h-8 rounded border ${active ? "bg-yellow-200 font-semibold" : "bg-white"}`}
                title={id}
              >
                {d}
              </button>
            );
          })}
        </div>

        {/* Snabbval: välj vardagar i vald vecka (mån–fre) */}
        <div className="mt-3 flex flex-wrap gap-2">
          <button
            className="px-3 py-1 border rounded"
            onClick={() => {
              // markera alla mån–fre i aktuell månad
              const nds: string[] = [];
              for (let d = 1; d <= daysInMonth; d++) {
                const dt = new Date(calendarYear, calendarMonth - 1, d);
                const wd = dt.getDay(); // 0=sön ... 6=lör
                if (wd >= 1 && wd <= 5) nds.push(iso(calendarYear, calendarMonth, d));
              }
              setSelectedDates(prev => Array.from(new Set([...prev, ...nds])).sort((a, b) => parseISO(a).getTime() - parseISO(b).getTime()));
              setData(prev => {
                const next = { ...prev };
                nds.forEach(id => { if (!next[id]) next[id] = []; });
                return next;
              });
            }}
          >
            Välj alla vardagar i månaden
          </button>
          <button
            className="px-3 py-1 border rounded"
            onClick={() => setSelectedDates([])}
          >
            Rensa alla datum
          </button>
        </div>
      </section>

      {/* Lägg till lektion / rast */}
      <section className="p-4 border rounded-xl bg-gray-50">
        <div className="grid gap-3 sm:grid-cols-5">
          <label className="text-sm">Start
            <input type="time" className="w-full mt-1 border rounded p-2" value={start} onChange={e => setStart(e.target.value)} step={300} />
          </label>
          <label className="text-sm">Slut
            <input type="time" className="w-full mt-1 border rounded p-2" value={end} onChange={e => setEnd(e.target.value)} step={300} />
          </label>
          <label className="text-sm">Ämne
            <input list="subjects" className="w-full mt-1 border rounded p-2" value={subject} onChange={e => setSubject(e.target.value)} />
            <datalist id="subjects">
              {Object.keys(SUBJECT_COLORS).map(s => <option key={s} value={s} />)}
            </datalist>
          </label>
          <label className="text-sm">Lärare
            <input className="w-full mt-1 border rounded p-2" value={teacher} onChange={e => setTeacher(e.target.value)} placeholder="t.ex. SAEL" />
          </label>
          <div className="flex items-end gap-2">
            <button onClick={() => addBlock()} className="px-4 py-2 rounded-lg bg-blue-600 text-white w-full">Lägg till lektion</button>
          </div>
        </div>
        <div className="mt-3 flex flex-wrap gap-2">
          <button onClick={() => addBlock("Rast")} className="px-4 py-2 rounded-lg bg-gray-700 text-white">Lägg till rast</button>
          <button onClick={exportXLSX} className="px-4 py-2 rounded-lg bg-gray-900 text-white">Exportera Excel (layout)</button>
          <button onClick={exportDOCX} className="px-4 py-2 rounded-lg bg-amber-600 text-white">Exportera Word (DOCX)</button>
          <button onClick={exportICS} className="px-4 py-2 rounded-lg bg-green-600 text-white">Exportera ICS</button>
        </div>
      </section>

      {/* Schemagrid */}
      <ScheduleGrid {...gridProps} />

      {/* Preview-modal */}
      {showPreview && (
        <div className="fixed inset-0 bg-black/50 z-50 flex items-center justify-center p-4" onClick={() => setShowPreview(false)}>
          <div className="bg-white rounded-xl shadow-xl max-w-[95vw] max-h-[90vh] w-[1100px] overflow-auto p-4" onClick={e => e.stopPropagation()}>
            <div className="flex justify-between items-center mb-3">
              <h2 className="text-xl font-semibold">Förhandsgranskning – Excel-layout</h2>
              <button className="px-3 py-1 rounded bg-gray-800 text-white" onClick={() => setShowPreview(false)}>Stäng</button>
            </div>
            <ScheduleGrid
              {...gridProps}
              readOnly
            />
          </div>
        </div>
      )}
    </main>
  );
}

/* ======= Återanvändbar grid-komponent ======= */
function ScheduleGrid(props: {
  data: Record<string, Block[]>;
  dates: string[];
  times: string[];
  step: number;
  dayStart: string;
  dayEnd: string;
  pxPerMinute: number;
  onDropToDate: (iso: string, e?: React.DragEvent) => void;
  onDragStart: (iso: string, idx: number) => void;
  onMouseDownMove: (e: React.MouseEvent, iso: string, idx: number) => void;
  onMouseDownResizeStart: (e: React.MouseEvent, iso: string, idx: number) => void;
  onMouseDownResizeEnd: (e: React.MouseEvent, iso: string, idx: number) => void;
  deleteBlock: (iso: string, idx: number) => void;
  colRefs: React.MutableRefObject<Record<string, HTMLDivElement | null>>;
  readOnly?: boolean;
}) {
  const { data, dates, times, step, dayStart, dayEnd, pxPerMinute,
    onDropToDate, onDragStart, onMouseDownMove, onMouseDownResizeStart, onMouseDownResizeEnd,
    deleteBlock, colRefs, readOnly } = props;

  const totalHeight = minutesDiff(dayStart, dayEnd) * pxPerMinute;

  return (
    <section className="w-full overflow-x-auto">
      <div className="relative border rounded-2xl shadow-sm">
        {/* vänster tider */}
        <div className="absolute left-0 top-0" style={{ width: LEFT_W }}>
          <div className="h-12 border-b flex items-center justify-center font-medium bg-gray-50 rounded-tl-2xl">Tid</div>
          {times.map((t) => (
            <div key={t} className="border-b text-xs flex items-center justify-center" style={{ height: ROW_H, width: LEFT_W }}>{t}</div>
          ))}
        </div>

        {/* rubriker */}
        <div className="ml-[90px]">
          <div className="grid" style={{ gridTemplateColumns: `repeat(${dates.length}, 1fr)` }}>
            {dates.map(d => {
              const dd = parseISO(d);
              const lbl = `${svWeekday(dd)} ${dd.getDate()}/${dd.getMonth() + 1}`;
              return (
                <div key={d} className="h-12 border-b flex items-center justify-center font-medium bg-gray-50 first:rounded-tr-2xl last:rounded-tr-2xl">
                  {lbl}
                </div>
              );
            })}
          </div>

          {/* kropp */}
          <div className="relative" style={{ height: totalHeight }}>
            {times.map((t, i) => (
              <div key={`row-${t}`} className="absolute left-0 right-0 border-b border-gray-200" style={{ top: i * ROW_H }} />
            ))}

            <div className="absolute inset-0 grid" style={{ gridTemplateColumns: `repeat(${dates.length}, 1fr)` }}>
              {dates.map(d => (
                <div
                  key={`col-${d}`}
                  className="relative border-l first:border-l-0"
                  onDragOver={e => !readOnly && e.preventDefault()}
                  onDrop={e => !readOnly && onDropToDate(d, e)}
                  ref={el => (colRefs.current[d] = el)}
                >
                  {(data[d] || []).map((b, idx) => {
                    const topRaw = (toMinutes(b.start) - toMinutes(dayStart)) * (ROW_H / step);
                    const heightRaw = (toMinutes(b.end) - toMinutes(b.start)) * (ROW_H / step);
                    const top = topRaw + ROW_BORDER;
                    const h = Math.max(6, heightRaw - ROW_BORDER * 2);
                    const color = SUBJECT_COLORS[b.subject] || "#e5e7eb";
                    const isOnTopLine = times.includes(b.start);
                    const isOnBottomLine = times.includes(b.end);

                    return (
                      <div
                        key={`${b.start}-${b.end}-${idx}`}
                        className="absolute left-2 right-2 rounded-md shadow-sm select-none"
                        draggable={!readOnly}
                        onDragStart={() => !readOnly && onDragStart(d, idx)}
                        style={{
                          boxSizing: "border-box", top, height: h, background: color,
                          borderStyle: "solid", borderColor: "#9CA3AF", borderWidth: "1px",
                          borderTopWidth: isOnTopLine ? "0px" : "1px",
                          borderBottomWidth: isOnBottomLine ? "0px" : "1px",
                          cursor: readOnly ? "default" : "grab",
                        } as React.CSSProperties}
                        title={`${b.subject} ${b.teacher} (${b.start}–${b.end})`}
                      >
                        {!readOnly && (
                          <>
                            <div className="absolute inset-x-2 top-2 bottom-2" onMouseDown={(e) => onMouseDownMove(e, d, idx)} />
                            <div className="absolute -top-1 left-1 right-1 h-2 rounded bg-black/20 cursor-n-resize"
                              onMouseDown={(e) => onMouseDownResizeStart(e, d, idx)} />
                            <div className="absolute -bottom-1 left-1 right-1 h-2 rounded bg-black/20 cursor-s-resize"
                              onMouseDown={(e) => onMouseDownResizeEnd(e, d, idx)} />
                          </>
                        )}
                        <div className="absolute top-0 left-1 text-[10px] font-bold leading-none">{b.start}</div>
                        <div className="absolute bottom-0 right-1 text-[10px] font-bold leading-none">{b.end}</div>
                        <div className="absolute inset-0 flex items-center justify-center font-semibold text-xs px-2 text-center">
                          {b.subject} {b.teacher && <span className="opacity-80">{b.teacher}</span>}
                        </div>
                        {!readOnly && (
                          <button
                            onClick={() => deleteBlock(d, idx)}
                            className="absolute -right-2 -top-2 w-6 h-6 rounded-full bg-red-600 text-white text-xs shadow"
                            title="Ta bort"
                          >✕</button>
                        )}
                      </div>
                    );
                  })}
                </div>
              ))}
            </div>
          </div>
        </div>
      </div>
    </section>
  );
}
