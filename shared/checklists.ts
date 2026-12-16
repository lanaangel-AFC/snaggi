// Inspection checklists: reusable templates and the answers recorded against them.
//
// A checklist belongs to one inspection (report). Items apply either once per visit
// ("visit") or to each location checked ("location", e.g. ID05). Items marked
// installOnly are shown only when installation was observed on the visit.
//
// Each answer is: Witnessed / Not witnessed, then (if witnessed) Satisfactory / Not
// satisfactory. A Not satisfactory answer raises a normal Snaggi record for the location
// so it carries forward until closed. The acceptance criteria are for the inspector's
// reference in the app only; they are never printed in the report.

export type ChecklistScope = "visit" | "location";

export interface ChecklistMeasureField {
  key: string;
  label: string;
  unit: string;
}

export interface ChecklistMeasure {
  fields: ChecklistMeasureField[];
  // Plain-language tolerance shown under the inputs.
  tolerance: string;
}

export interface ChecklistItem {
  no: number;
  // Parts of one numbered item (5a Folds, 5b Corners, 5c Routing): each part is answered,
  // photographed and raised separately; group is the item's title shown above its parts.
  part?: string;
  group?: string;
  key: string;
  title: string;
  scope: ChecklistScope;
  installOnly?: boolean;
  criteria: string; // inspector reference only (not in the report)
  specRef?: string; // inspector reference only
  measure?: ChecklistMeasure;
}

export interface ChecklistTemplate {
  key: string;
  name: string;
  // UID format a project gets if it has none when the checklist is started.
  uidFormat: { pattern: string; parts: Array<{ key: string; label: string; options: string[] }> };
  visitLocation: string; // location code used for the once-per-visit items' records
  // Only offered on projects ticked as a reclad project (Edit Project).
  recladOnly?: boolean;
  items: ChecklistItem[];
}

// Templates a project may start: reclad-only templates need the project's reclad tick.
export function templatesForProject(project: { recladProject?: boolean | number | null } | null | undefined): ChecklistTemplate[] {
  return CHECKLIST_TEMPLATES.filter((t) => !t.recladOnly || !!project?.recladProject);
}

export const FACADE_RECLAD_VMU_PMU: ChecklistTemplate = {
  key: "facade-reclad-vmu-pmu",
  name: "Façade reclad – VMU/PMU preparation",
  recladOnly: true,
  uidFormat: {
    pattern: "{location}-{item}",
    parts: [
      { key: "location", label: "Location ID", options: [] },
      { key: "item", label: "Checklist item", options: [] },
    ],
  },
  visitLocation: "SITE",
  items: [
    {
      no: 1, key: "storage", title: "Panel storage and protection", scope: "visit",
      criteria: "On stillages or level bearers, clear of ground and standing water, dry and ventilated, within stack heights, restrained against wind. Factory film, edge protection and interleaves intact. Lifted, not dragged, twisted or bent. Damaged panels set aside and labelled. Sealants, primers and tapes stored per manufacturer and within shelf life.",
      specRef: "4.7, 5.7, 6.5, App F item 4",
    },
    {
      no: 2, key: "weather", title: "Weather protection and make-safe", scope: "visit",
      criteria: "Open areas weather-protected; make-safe procedure for end of shift and weekends in place.",
      specRef: "2.6.1, 6.6, App F item 1d",
    },
    {
      no: 3, key: "panelId", title: "Panel ID and location", scope: "location",
      criteria: "Panel marked with ID matching the shop drawings (IFC Rev 2) and the agreed VMU/PMU mark-up. Markings removable or concealed once installed.",
      specRef: "6.3.4, 5.2.1, App F item 3b.iii",
    },
    {
      no: 4, key: "finish", title: "Finish, face and coating", scope: "location",
      criteria: "3 mm solid aluminium, element13 Silver 3001, matches approved sample; no colour or gloss variation. Sight along the face at a low angle: no stiffener or tape read-through, dimpling or waviness. Edges free of burrs; coating free of scratches, chips and edge damage.",
      specRef: "5.2.1, 3.2, 4.7, App D",
    },
    {
      no: 5, part: "a", group: "Folds, corners and routing", key: "folds", title: "Folds", scope: "location",
      criteria: "Clean sharp folds; no cracking, whitening or coating crazing at bends.",
      specRef: "3.2, App D (Folding)",
    },
    {
      no: 5, part: "b", group: "Folds, corners and routing", key: "corners", title: "Corners", scope: "location",
      criteria: "Corners neatly formed, closed and square, as drawn; no cracking, whitening or coating crazing at corners.",
      specRef: "3.2, App D (Folding)",
    },
    {
      no: 5, part: "c", group: "Folds, corners and routing", key: "routing", title: "Routing", scope: "location",
      criteria: "Routed fold lines straight and on the drawn line, consistent depth, no cut-through or read-through on the face; swarf removed.",
      specRef: "3.2, App D (Folding)",
    },
    {
      no: 6, key: "weeps", title: "Weep holes", scope: "location",
      criteria: "Weep holes where drawn, min 10 mm, clear of swarf, concealed from view.",
      specRef: "3.4, 5.5, 5.6, 5.10.3",
      measure: { fields: [{ key: "weep", label: "Smallest weep", unit: "mm" }], tolerance: "≥ 10 mm" },
    },
    {
      no: 7, key: "hooks", title: "Hook extrusions", scope: "location",
      criteria: "EX28 hooks pre-fixed at drawn centres with 316 stainless fasteners, not overdriven, isolation where drawn.",
      specRef: "3.4, 5.5, 5.6, 5.10.3",
    },
    {
      no: 8, key: "stripout", title: "Old cladding removed, existing framing sound", scope: "location",
      criteria: "ACP, non-compliant insulation, wall wrap and plastic/timber packers removed. Retained framing sound, no significant corrosion; members under 1.15 mm BMT replaced. Curtain wall, gaskets, glazing, fire stops and smoke seals undamaged or reinstated.",
      specRef: "1.2.1, 3.6, 4.2, App F items 2c–2h",
    },
    {
      no: 9, part: "a", group: "Subframe, hook rails and stiffeners", key: "subframe", title: "Subframe", scope: "location",
      criteria: "Alloy and sections as drawn; 12G 316 stainless screws at 300 mm centres; plumb and level within ±3 mm per 3 m.",
      specRef: "5.5, 5.6; External Cladding WMS 9.2",
      measure: { fields: [{ key: "deviation", label: "Max deviation per 3 m", unit: "mm" }], tolerance: "≤ 3 mm per 3 m" },
    },
    {
      no: 9, part: "b", group: "Subframe, hook rails and stiffeners", key: "hookrails", title: "Hook rails", scope: "location",
      criteria: "Hook rails as drawn; 12G 316 stainless screws at 300 mm centres; plumb and level within ±3 mm per 3 m.",
      specRef: "5.5, 5.6; External Cladding WMS 9.2",
    },
    {
      no: 9, part: "c", group: "Subframe, hook rails and stiffeners", key: "stiffeners", title: "Stiffeners", scope: "location",
      criteria: "Angle stiffeners at all bends and corners set in structural sealant. EX30 stiffeners at max 300 mm (corner zone) or 450 mm (general), ends mechanically fixed, structural silicone continuous with no voids (VHB only secondary).",
      specRef: "3.2, 5.7.2, App D (Stiffeners); Duratec ITP item 8",
      measure: { fields: [{ key: "corner", label: "Max stiffener spacing, corner zone", unit: "mm" }, { key: "general", label: "Max stiffener spacing, general", unit: "mm" }], tolerance: "≤ 300 mm corner zone, ≤ 450 mm general" },
    },
    {
      no: 10, key: "isolation", title: "Dissimilar metal isolation and packers", scope: "location",
      criteria: "Isolation tape or approved separation wherever aluminium, galvanised and stainless steel touch. Compliant non-conductive packers only; extra subframe instead of tall packer stacks.",
      specRef: "5.10.3, 5.10.8, App F items 7e, 9d",
    },
    {
      no: 11, key: "closein", title: "Framing checked before close-in", scope: "location",
      criteria: "Framing, fixings and isolation inspected and photographed before panels close them in.",
      specRef: "Duratec ITP item 13",
    },
    {
      no: 12, key: "engagement", title: "Hook engagement and fixing", scope: "location", installOnly: true,
      criteria: "Full hook engagement along the panel length before release; secured with 14G 316 stainless screws with Loctite where drawn; not overdriven.",
      specRef: "5.6.2; Duratec ITP item 12",
    },
    {
      no: 13, key: "joints", title: "Joints and alignment", scope: "location", installOnly: true,
      criteria: "Joints 15 mm ±3 mm, even and flush; lines match adjacent panels and existing façade.",
      specRef: "App F items 7b, 7f, 8a",
      measure: { fields: [{ key: "min", label: "Narrowest joint", unit: "mm" }, { key: "max", label: "Widest joint", unit: "mm" }], tolerance: "12 to 18 mm" },
    },
    {
      no: 14, key: "sealing", title: "Inside corner, junctions and sealing", scope: "location", installOnly: true,
      criteria: "Inside corner angle fitted, joints even, flashing and seal continuous. Secondary flashings and seal laps at new/existing junctions; drainage continuous to outside. Prosil 41LM, correct backer rod not pierced, clean dry surfaces, primer if required, tooled flat or concave; open drained joints left open; weeps clear.",
      specRef: "3.4, 5.7.3, 5.10.2, App F items 7g, 7i, 8c",
    },
    {
      no: 15, key: "benchmark", title: "Oil canning, colour and benchmark photos", scope: "location", installOnly: true,
      criteria: "View from oblique angles, close up and from ground in different light; record any oil canning or distortion. Consistent colour and gloss; no install damage. Benchmark photos from fixed, recorded positions.",
      specRef: "5.2.1; Duratec ITP item 18",
    },
  ],
};

export const CHECKLIST_TEMPLATES: ChecklistTemplate[] = [FACADE_RECLAD_VMU_PMU];

export function getChecklistTemplate(key: unknown): ChecklistTemplate | null {
  return CHECKLIST_TEMPLATES.find((t) => t.key === key) || null;
}

export type Witnessed = "" | "witnessed" | "not_witnessed";
export type Outcome = "" | "satisfactory" | "not_satisfactory";

// Witnessed items need at least one photo.
export function needsPhoto(e: ChecklistEntry | undefined): boolean {
  return e?.witnessed === "witnessed";
}

export interface ChecklistEntry {
  witnessed: Witnessed;
  outcome: Outcome;
  comment: string;
  measurements: Record<string, string>;
  defectId?: number | null; // record raised for a Not satisfactory answer
}

export interface ChecklistPhoto {
  id: number;
  entryKey: string;
  filename: string;
  caption: string;
  createdAt: string;
}

export interface InspectionChecklist {
  id: number;
  reportId: number;
  projectId: number;
  templateKey: string;
  installObserved: boolean;
  locations: string[];
  entries: Record<string, ChecklistEntry>; // keyed by entryKey(item, location)
  photos?: ChecklistPhoto[];
  createdAt: string;
  updatedAt: string;
}

// "storage@" for a visit item, "folds@ID05" for a location item.
export function entryKey(item: Pick<ChecklistItem, "key" | "scope">, location: string): string {
  return item.scope === "visit" ? `${item.key}@` : `${item.key}@${location}`;
}

export function emptyEntry(): ChecklistEntry {
  return { witnessed: "", outcome: "", comment: "", measurements: {}, defectId: null };
}

// Location IDs are written IDxx (ID01, ID26). Accepts "5", "id5", "ID 05".
export function normaliseLocationId(raw: unknown): string {
  const t = String(raw ?? "").trim().toUpperCase().replace(/\s+/g, "");
  const m = /^(?:ID)?(\d{1,3})$/.exec(t);
  if (m) return `ID${m[1].padStart(2, "0")}`;
  return t;
}

export function itemNoText(no: number): string {
  return String(no).padStart(2, "0");
}

// "5a" on screen and in the report; "05a" in a raised record's ID.
export function itemLabel(item: Pick<ChecklistItem, "no" | "part">): string {
  return `${item.no}${item.part || ""}`;
}
export function itemCode(item: Pick<ChecklistItem, "no" | "part">): string {
  return `${itemNoText(item.no)}${item.part || ""}`;
}
export function itemFullTitle(item: Pick<ChecklistItem, "group" | "title">): string {
  return item.group ? `${item.group} \u2013 ${item.title}` : item.title;
}

// Measurement check against the item's tolerance: true = within, false = outside,
// null = not enough values entered (or no measurement on this item).
export function measurementWithin(item: ChecklistItem, m: Record<string, string> | undefined): boolean | null {
  if (!item.measure) return null;
  const n = (k: string) => {
    const v = parseFloat(String(m?.[k] ?? "").replace(",", "."));
    return isFinite(v) ? v : null;
  };
  switch (item.key) {
    case "stiffeners": {
      const c = n("corner"), g = n("general");
      if (c == null && g == null) return null;
      return (c == null || c <= 300) && (g == null || g <= 450);
    }
    case "weeps": { const w = n("weep"); return w == null ? null : w >= 10; }
    case "subframe": { const d = n("deviation"); return d == null ? null : Math.abs(d) <= 3; }
    case "joints": {
      const a = n("min"), b = n("max");
      if (a == null && b == null) return null;
      return (a == null || (a >= 12 && a <= 18)) && (b == null || (b >= 12 && b <= 18));
    }
    default: return null;
  }
}

// Measurement summary for the report, e.g. "Narrowest joint: 13 mm; Widest joint: 17 mm".
export function measurementSummary(item: ChecklistItem, m: Record<string, string> | undefined): string {
  if (!item.measure) return "";
  const parts = item.measure.fields
    .map((f) => {
      const v = String(m?.[f.key] ?? "").trim();
      return v ? `${f.label}: ${v} ${f.unit}` : "";
    })
    .filter(Boolean);
  return parts.join("; ");
}

export function resultLabel(e: ChecklistEntry | undefined): string {
  if (!e) return "";
  if (e.witnessed === "not_witnessed") return "Not witnessed";
  if (e.witnessed === "witnessed") {
    if (e.outcome === "satisfactory") return "Satisfactory";
    if (e.outcome === "not_satisfactory") return "Not satisfactory";
    return "Witnessed";
  }
  return "";
}

// Rows for the report, in template order: visit items first, then each location.
// Items with no answer are left out; install-only items are left out when installation
// was not observed.
export interface ChecklistReportRow {
  no: string;
  title: string;
  result: string;
  comment: string;
  defectId: number | null;
  photos: ChecklistPhoto[];
}
export interface ChecklistReportSection {
  location: string | null; // null = once-per-visit items
  rows: ChecklistReportRow[];
}

export function checklistReportSections(cl: InspectionChecklist | null | undefined): ChecklistReportSection[] {
  if (!cl) return [];
  const tpl = getChecklistTemplate(cl.templateKey);
  if (!tpl) return [];
  const show = (it: ChecklistItem) => !it.installOnly || cl.installObserved;
  const rowFor = (it: ChecklistItem, loc: string): ChecklistReportRow | null => {
    const e = cl.entries?.[entryKey(it, loc)];
    const result = resultLabel(e);
    if (!e || !result) return null;
    const bits = [measurementSummary(it, e.measurements), String(e.comment || "").trim()].filter(Boolean);
    const key = entryKey(it, loc);
    const photos = (cl.photos || []).filter((p) => p.entryKey === key);
    return { no: itemLabel(it), title: itemFullTitle(it), result, comment: bits.join(". "), defectId: e.defectId ?? null, photos };
  };
  const out: ChecklistReportSection[] = [];
  const visitRows = tpl.items.filter((i) => i.scope === "visit" && show(i)).map((i) => rowFor(i, "")).filter(Boolean) as ChecklistReportRow[];
  if (visitRows.length) out.push({ location: null, rows: visitRows });
  for (const loc of cl.locations || []) {
    const rows = tpl.items.filter((i) => i.scope === "location" && show(i)).map((i) => rowFor(i, loc)).filter(Boolean) as ChecklistReportRow[];
    if (rows.length) out.push({ location: loc, rows });
  }
  return out;
}

// Comment cell text for the report: the comment, then "See ID05-06." when a record was raised.
export function checklistCommentText(r: { comment: string; uid?: string | null }): string {
  const c = String(r.comment || "").trim();
  const see = r.uid ? `See ${r.uid}.` : "";
  if (!c) return see;
  if (!see) return c;
  return `${c}${/[.!?]$/.test(c) ? "" : "."} ${see}`;
}
