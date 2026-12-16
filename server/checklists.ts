// Inspection checklist routes (one checklist per inspection). See shared/checklists.ts.
import type { Express } from "express";
import { storage, sqlite } from "./storage";
import { parseUidFormat } from "@shared/uid-format";
import {
  getChecklistTemplate, CHECKLIST_TEMPLATES, entryKey, normaliseLocationId, itemNoText, itemCode, itemFullTitle,
  type InspectionChecklist, type ChecklistEntry,
} from "@shared/checklists";

export function listChecklistPhotos(checklistId: number) {
  return (sqlite.prepare(`SELECT * FROM checklist_photos WHERE checklist_id = ? ORDER BY created_at, id`).all(checklistId) as any[])
    .map((p) => ({ id: p.id, entryKey: p.entry_key, filename: p.filename, caption: p.caption || "", createdAt: p.created_at }));
}

function rowToChecklist(r: any): InspectionChecklist | null {
  if (!r) return null;
  const j = (v: any, d: any) => { try { const x = JSON.parse(v); return x ?? d; } catch { return d; } };
  return {
    id: r.id, reportId: r.report_id, projectId: r.project_id, templateKey: r.template_key,
    installObserved: !!r.install_observed,
    locations: Array.isArray(j(r.locations, [])) ? j(r.locations, []) : [],
    entries: j(r.entries, {}) || {},
    createdAt: r.created_at, updatedAt: r.updated_at || r.created_at,
    photos: listChecklistPhotos(r.id),
  };
}

export function getChecklistForReport(reportId: number): InspectionChecklist | null {
  return rowToChecklist(sqlite.prepare(`SELECT * FROM inspection_checklists WHERE report_id = ?`).get(reportId));
}

function getChecklist(id: number): InspectionChecklist | null {
  return rowToChecklist(sqlite.prepare(`SELECT * FROM inspection_checklists WHERE id = ?`).get(id));
}

// Removes the inspection's checklist and its photo rows; returns the photo filenames so
// the caller can delete the files.
export function deleteChecklistForReport(reportId: number): string[] {
  const cl: any = sqlite.prepare(`SELECT id FROM inspection_checklists WHERE report_id = ?`).get(reportId);
  if (!cl) return [];
  const files = listChecklistPhotos(cl.id).map((p) => p.filename);
  sqlite.prepare(`DELETE FROM checklist_photos WHERE checklist_id = ?`).run(cl.id);
  sqlite.prepare(`DELETE FROM inspection_checklists WHERE id = ?`).run(cl.id);
  return files;
}

// Removes a location's photo rows; returns their filenames.
function deleteLocationPhotos(checklistId: number, loc: string): string[] {
  const rows = listChecklistPhotos(checklistId).filter((p) => p.entryKey.endsWith(`@${loc}`));
  for (const p of rows) sqlite.prepare(`DELETE FROM checklist_photos WHERE id = ?`).run(p.id);
  return rows.map((p) => p.filename);
}

const clean = (v: unknown, max = 4000) => String(v ?? "").slice(0, max);

function cleanEntry(raw: any, prev?: ChecklistEntry): ChecklistEntry {
  const w = ["", "witnessed", "not_witnessed"].includes(raw?.witnessed) ? raw.witnessed : (prev?.witnessed ?? "");
  let o = ["", "satisfactory", "not_satisfactory"].includes(raw?.outcome) ? raw.outcome : (prev?.outcome ?? "");
  if (w !== "witnessed") o = ""; // an outcome only applies to something witnessed
  const m: Record<string, string> = { ...(prev?.measurements || {}) };
  if (raw?.measurements && typeof raw.measurements === "object") {
    for (const [k, v] of Object.entries(raw.measurements)) m[String(k).slice(0, 40)] = clean(v, 40);
  }
  return {
    witnessed: w, outcome: o,
    comment: raw?.comment !== undefined ? clean(raw.comment) : (prev?.comment ?? ""),
    measurements: m,
    defectId: raw?.defectId !== undefined ? (raw.defectId == null ? null : Number(raw.defectId)) : (prev?.defectId ?? null),
  };
}

export function registerChecklistRoutes(app: Express, removeFiles: (names: string[]) => void = () => {}) {
  app.get("/api/checklist-templates", (_req, res) => {
    res.json(CHECKLIST_TEMPLATES);
  });

  app.get("/api/reports/:id/checklist", (req, res) => {
    res.json(getChecklistForReport(Number(req.params.id)));
  });

  // Start a checklist on an inspection. A project with no UID format takes the
  // template's (Location ID-Item No.), so checklist records are named by location.
  app.post("/api/reports/:id/checklist", async (req, res) => {
    const reportId = Number(req.params.id);
    const report = await storage.getReport(reportId);
    if (!report) return res.status(404).json({ message: "Inspection not found" });
    const tpl = getChecklistTemplate(req.body?.templateKey);
    if (!tpl) return res.status(400).json({ message: "Unknown checklist" });
    const existing = getChecklistForReport(reportId);
    if (existing) return res.json(existing);
    const project: any = await storage.getProject(report.projectId);
    if (tpl.recladOnly && !project?.recladProject) {
      return res.status(400).json({ message: "This checklist is only available on reclad projects. Tick 'Reclad project' in Edit Project first." });
    }
    if (project && !parseUidFormat(project.uidFormat)) {
      const def = await storage.getDefectsByProject(project.id);
      if (def.length === 0) {
        await storage.updateProject(project.id, { uidFormat: JSON.stringify(tpl.uidFormat) } as any);
      }
    }
    const now = new Date().toISOString();
    const info = sqlite.prepare(`INSERT INTO inspection_checklists (report_id, project_id, template_key, install_observed, locations, entries, created_at, updated_at) VALUES (?, ?, ?, 0, '[]', '{}', ?, ?)`)
      .run(reportId, report.projectId, tpl.key, now, now);
    res.status(201).json(getChecklist(Number(info.lastInsertRowid)));
  });

  // Partial update: installObserved, addLocation, removeLocation, renameLocation
  // {from,to}, and entries (merged per key).
  app.patch("/api/checklists/:id", (req, res) => {
    const id = Number(req.params.id);
    const cl = getChecklist(id);
    if (!cl) return res.status(404).json({ message: "Checklist not found" });
    const tpl = getChecklistTemplate(cl.templateKey);
    const body = req.body || {};
    let locations = [...cl.locations];
    const entries = { ...cl.entries };

    if (body.installObserved !== undefined) cl.installObserved = !!body.installObserved;
    if (body.addLocation !== undefined) {
      const loc = normaliseLocationId(body.addLocation);
      if (!loc) return res.status(400).json({ message: "Enter a location ID, e.g. ID05" });
      if (!/^[A-Z0-9.]+$/.test(loc)) return res.status(400).json({ message: "Location IDs use letters and numbers only, e.g. ID05" });
      if (loc === tpl?.visitLocation) return res.status(400).json({ message: `${loc} is reserved for the site-wide items` });
      if (!locations.includes(loc)) locations.push(loc);
    }
    if (body.removeLocation !== undefined) {
      const loc = String(body.removeLocation);
      const linked = Object.entries(entries).some(([k, e]) => k.endsWith(`@${loc}`) && e.defectId);
      if (linked) return res.status(400).json({ message: `${loc} has a record raised from the checklist. Delete that record first.` });
      locations = locations.filter((l) => l !== loc);
      removeFiles(deleteLocationPhotos(id, loc));
      for (const k of Object.keys(entries)) if (k.endsWith(`@${loc}`)) delete entries[k];
    }
    if (body.entries && typeof body.entries === "object") {
      for (const [k, raw] of Object.entries(body.entries)) {
        const [itemKey] = k.split("@");
        if (!tpl?.items.some((i) => i.key === itemKey)) continue;
        entries[k] = cleanEntry(raw, entries[k]);
      }
    }
    sqlite.prepare(`UPDATE inspection_checklists SET install_observed = ?, locations = ?, entries = ?, updated_at = ? WHERE id = ?`)
      .run(cl.installObserved ? 1 : 0, JSON.stringify(locations), JSON.stringify(entries), new Date().toISOString(), id);
    res.json(getChecklist(id));
  });

  // Raise a record for a Not satisfactory answer: the record is named Location-Item
  // (ID05-06; site-wide items SITE-02) and carries forward like any other record.
  app.post("/api/checklists/:id/raise-record", async (req, res) => {
    try {
      const cl = getChecklist(Number(req.params.id));
      if (!cl) return res.status(404).json({ message: "Checklist not found" });
      const tpl = getChecklistTemplate(cl.templateKey)!;
      const item = tpl.items.find((i) => i.key === req.body?.itemKey);
      if (!item) return res.status(400).json({ message: "Unknown checklist item" });
      const loc = item.scope === "visit" ? "" : String(req.body?.location || "");
      if (item.scope === "location" && !cl.locations.includes(loc)) return res.status(400).json({ message: "Add the location first" });
      const why = clean(req.body?.why).trim();
      const action = clean(req.body?.action).trim();
      if (!why || !action) return res.status(400).json({ message: "Say why it is not satisfactory and what is required" });
      const key = entryKey(item, loc);
      const entry = cl.entries[key];
      if (entry?.defectId) {
        const existing = await storage.getDefect(entry.defectId);
        if (existing) return res.status(400).json({ message: `Record ${existing.uid} is already raised for this item` });
      }
      const project: any = await storage.getProject(cl.projectId);
      const fmt = parseUidFormat(project?.uidFormat);
      const locationCode = loc || tpl.visitLocation;
      const parts: Record<string, string> = {};
      let uid = `${locationCode}-${itemCode(item)}`;
      if (fmt) {
        // Fill the format's first part with the location and the second with the item
        // number, whatever the parts are called in project setup.
        fmt.parts.forEach((p, i) => { parts[p.key] = i === 0 ? locationCode : i === 1 ? itemCode(item) : ""; });
      }
      const existingInReport = await storage.getDefectsByReport(cl.reportId);
      if (existingInReport.some((d) => d.uid === uid)) return res.status(400).json({ message: `Record ${uid} already exists in this inspection` });
      const cats: any[] = (() => { try { return JSON.parse(project?.categories || "[]"); } catch { return []; } })();
      const categoryCode = cats.some((c) => c.code === "RR") ? "RR" : (cats[0]?.code ?? null);
      const report = await storage.getReport(cl.reportId);
      const today = new Date().toISOString().slice(0, 10);
      const defect = await storage.createDefect({
        projectId: cl.projectId, reportId: cl.reportId, uid,
        dateOpened: (report as any)?.inspectionDate || today,
        comment: `${itemFullTitle(item)}: ${why}`,
        actionRequired: action,
        assignedTo: clean(req.body?.assignedTo || "Contractor", 200),
        dueDate: clean(req.body?.dueDate || "", 20),
        verificationMethod: "visual_inspection",
        verificationPerson: "Consultant",
        status: "open", recordType: "defect", actionNeeded: true,
        locationStructured: fmt ? JSON.stringify(parts) : null,
        categoryCode, audience: "both",
      } as any);
      entries_set(cl, key, { ...(entry || {}), witnessed: "witnessed", outcome: "not_satisfactory", defectId: defect.id } as any);
      res.status(201).json({ defect, checklist: getChecklist(cl.id) });
    } catch (err: any) {
      console.error("raise-record failed", err);
      res.status(500).json({ message: err.message || "Could not raise the record" });
    }
  });
}

function entries_set(cl: InspectionChecklist, key: string, raw: any) {
  const entries = { ...cl.entries, [key]: cleanEntry(raw, cl.entries[key]) };
  sqlite.prepare(`UPDATE inspection_checklists SET entries = ?, updated_at = ? WHERE id = ?`)
    .run(JSON.stringify(entries), new Date().toISOString(), cl.id);
}
