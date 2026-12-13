import type { Express } from "express";
import express from "express";
import { registerDictationRoutes } from "./word-library";
import { registerChecklistRoutes, getChecklistForReport, deleteChecklistForReport, listChecklistPhotos } from "./checklists";
import { createServer, type Server } from "http";
import { storage, dataDir, sqlite, getGlobalSettings, addGlobalWorkType, cleanupCustomWorkTypes, addToCategoryLibrary, removeFromCategoryLibrary, isNoteRecord, nextNoteRef, hasEarlierCopies } from "./storage";
import {
  buildActionSummaryInput,
  generateActionSummary,
  isActionSummaryStale,
  type ActionSummaryInputs,
} from "./action-summary";
import { insertProjectSchema, insertDefectSchema, insertReportSchema, insertElevationSchema, insertMarkerSchema, insertDefectLocationSchema } from "@shared/schema";
import { getLocationDimensions, parseLocationStructured } from "@shared/location";
import { parseUidFormat, renderUid, describeUidFormat, uidValues, type UidFormat } from "@shared/uid-format";
import {
  listInstructions, getInstruction, createInstruction, updateInstruction, deleteInstruction,
  getInstructionHistory, setInstructionPhotos, validateInstruction, instructionsForReport,
} from "./instructions";
import { escapeCsvField } from "@shared/csv";
import multer from "multer";
import path from "path";
import fs from "fs";
import sharp from "sharp";
import archiver from "archiver";

// WP6: "SE Sealant" style label for a work type code (project custom list, then the
// global list, then the code itself).
function labelForWorkType(project: any, code: string): string {
  let custom: { code: string; label: string }[] = [];
  try { custom = JSON.parse(project?.customWorkTypes || "[]"); } catch {}
  const hit = custom.find((w) => w.code === code) || getGlobalSettings().workTypes.find((w) => w.code === code);
  return hit?.label ? `${code} ${hit.label}` : code;
}

const uploadDir = path.join(dataDir, "uploads");
const thumbDir = path.join(dataDir, "thumbs");
if (!fs.existsSync(uploadDir)) fs.mkdirSync(uploadDir, { recursive: true });
if (!fs.existsSync(thumbDir)) fs.mkdirSync(thumbDir, { recursive: true });

// Delete checklist photo files (original and thumbnail).
function removeChecklistFiles(names: string[]) {
  for (const n of names) {
    for (const dir of [uploadDir, thumbDir]) {
      try { const f = path.join(dir, path.basename(n)); if (fs.existsSync(f)) fs.unlinkSync(f); } catch { /* ignore */ }
    }
  }
}

// Shrink an uploaded original (max 2000 px) and write the 800 px export thumbnail.
async function processUploadedPhoto(filename: string) {
  const origPath = path.join(uploadDir, filename);
  const tmpPath = `${origPath}.resized.tmp`;
  try {
    await sharp(origPath).rotate().resize(2000, 2000, { fit: "inside", withoutEnlargement: true }).jpeg({ quality: 82 }).toFile(tmpPath);
    fs.renameSync(tmpPath, origPath);
  } catch (err) {
    console.warn("Checklist photo resize failed; keeping raw upload:", err);
    try { if (fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath); } catch { /* ignore */ }
  }
  try {
    await sharp(origPath).rotate().resize(800, 800, { fit: "inside", withoutEnlargement: true }).jpeg({ quality: 72 }).toFile(path.join(thumbDir, filename));
  } catch (err) {
    console.warn("Checklist thumbnail failed:", err);
  }
}

const diskStorage = multer.diskStorage({
  destination: (_req, _file, cb) => cb(null, uploadDir),
  filename: (_req, file, cb) => {
    const ext = path.extname(file.originalname);
    const name = `${Date.now()}-${Math.random().toString(36).slice(2, 8)}${ext}`;
    cb(null, name);
  },
});

const upload = multer({
  storage: diskStorage,
  limits: { fileSize: 20 * 1024 * 1024 },
  fileFilter: (_req, file, cb) => {
    if (file.mimetype.startsWith("image/")) {
      cb(null, true);
    } else {
      cb(new Error("Only image files are allowed"));
    }
  },
});

// Separate multer for elevation uploads (accepts images + PDFs)
const elevationUpload = multer({
  storage: diskStorage,
  limits: { fileSize: 20 * 1024 * 1024 },
  fileFilter: (_req, file, cb) => {
    if (file.mimetype.startsWith("image/") || file.mimetype === "application/pdf") {
      cb(null, true);
    } else {
      cb(new Error("Only image and PDF files are allowed"));
    }
  },
});

// Format a photo's "age" annotation used by the export: "(added DD MMM YYYY)" when
// the photo originated in a report other than the current one, else null.
function formatPhotoAge(photo: any, currentReportId: number | null): string | null {
  const origin = photo.originReportId ?? photo.origin_report_id ?? null;
  if (origin == null || currentReportId == null || origin === currentReportId) return null;
  const raw = photo.createdAt ?? photo.created_at ?? photo.uploadedAt ?? null;
  if (!raw) return null;
  const d = new Date(raw);
  if (isNaN(d.getTime())) return null;
  const day = String(d.getDate()).padStart(2, "0");
  const mon = d.toLocaleString("en-AU", { month: "short" });
  return `(added ${day} ${mon} ${d.getFullYear()})`;
}

// COMPUTED display status for API responses. Stored status stays lowercase
// (open/complete/archived); the API surface uses proper-case display values.
// "Amended" is computed in the live UI from amendment state; the base mapping here
// returns Open/Closed/Archived and callers may override to "Amended" when relevant.
function computeDisplayStatus(status: string): "Open" | "Closed" | "Archived" {
  if (status === "complete") return "Closed";
  if (status === "archived") return "Archived";
  return "Open";
}

// Project UID format (shared/uid-format.ts). In a formatted project the location parts
// live in location_structured and the server builds the UID from them, so the form
// can never store a UID that disagrees with its own location.
function uidFormatParts(fmt: UidFormat, raw: unknown): Record<string, string> {
  const loc = parseLocationStructured(raw);
  const out: Record<string, string> = {};
  for (const p of fmt.parts) {
    const v = String(loc[p.key] ?? "").trim();
    if (v) out[p.key] = v;
  }
  return out;
}
function uidFormatMissingMessage(fmt: UidFormat): string {
  return `Enter the ${fmt.parts.map((p) => p.label).join(", ")} so the record can be given a UID (${describeUidFormat(fmt)})`;
}
function uidFormatDuplicateMessage(uid: string): string {
  return `${uid} already has a record in this inspection. Open that record and add to it instead.`;
}

// Assemble a defect's proposed UID from its structured columns, honoring the project's
// location dimensions and which UID parts are enabled. Single source of truth for the
// UID-migration preview AND apply so the proposed value can never diverge between them.
function assembleProposedUid(
  d: any,
  locationDimensions: string[],
  enabled: Record<string, boolean>,
): string {
  const segs: string[] = [];
  for (const dim of locationDimensions) {
    if (enabled[dim] === false) continue;
    let v: string | null = null;
    if (dim === "elevation") v = d.elevation_code;
    else if (dim === "drop") v = d.drop_code ? String(d.drop_code).padStart(2, "0") : null;
    else if (dim === "level") v = d.level_code ? String(d.level_code).padStart(2, "0") : null;
    else if (dim === "stage") v = d.drop_code ?? d.elevation_code;
    else v = d[dim] ?? null;
    if (v != null && String(v).trim() !== "") segs.push(String(v));
  }
  if (enabled.workType !== false && d.work_type_code) segs.push(String(d.work_type_code));
  if (d.seq_number) segs.push(String(d.seq_number).padStart(2, "0"));
  return segs.join("-");
}

// Non-destructive API enrichment for a defect. ADDS fields only (never removes the
// existing ones the client already reads). Stage A: observation alias, displayStatus,
// locationStructured passthrough, and a shaped photos array. history[] deferred to
// Prompt 2 (empty array for now).
async function enrichDefect(d: any): Promise<any> {
  const currentReportId = d.reportId ?? d.report_id ?? null;
  const photos = await storage.getPhotosByDefect(d.id);
  const shapedPhotos = photos.map((p: any) => {
    const origin = p.originReportId ?? p.origin_report_id ?? null;
    return {
      ...p,
      url: `/api/uploads/${p.filename}`,
      caption: p.caption ?? null,
      // capture_date falls back to createdAt when the client hasn't set captureDate yet.
      capture_date: p.captureDate ?? p.capture_date ?? p.createdAt ?? p.created_at ?? null,
      // age = "current" iff the photo FIRST appeared in the current report.
      photoAge: currentReportId != null && origin === currentReportId ? "current" : "prior",
      age: formatPhotoAge(p, currentReportId),
    };
  });

  // "Amended this inspection" — the ONE place this is derived server-side. True when any
  // history/note/status row exists with reportId === the defect's current report.
  const [obs, act, notes, stat] = await Promise.all([
    storage.getObservationHistory(d.id),
    storage.getActionHistory(d.id),
    storage.getInspectionNotes(d.id),
    storage.getStatusHistory(d.id),
  ]);
  const amendedThisInspection = currentReportId != null && (
    obs.some((h) => h.reportId === currentReportId) ||
    act.some((h) => h.reportId === currentReportId) ||
    notes.some((n) => n.reportId === currentReportId) ||
    stat.some((s) => s.reportId === currentReportId)
  );
  // "carriedUnchanged" is the complement for a non-new (cloned) record.
  const carriedUnchanged = !amendedThisInspection;

  return {
    ...d,
    observation: d.comment, // alias per spec — DO NOT rename the stored column
    displayStatus: computeDisplayStatus(d.status),
    locationStructured: d.locationStructured ?? null,
    legacyId: d.legacyId ?? null, // Stage 1: always NULL (Stage 2 populates)
    history: [], // unified history served by GET /api/defects/:id/history
    amendedThisInspection,
    carriedUnchanged,
    photos: shapedPhotos,
  };
}

export async function registerRoutes(
  httpServer: Server,
  app: Express
): Promise<Server> {

  // Inspection checklists (shared/checklists.ts).
  registerChecklistRoutes(app, removeChecklistFiles);
  // WP7: dictation with the shared AFC word library (github.com/lanaangel-AFC/afc-word-library).
  registerDictationRoutes(app, {
    dataDir,
    getOpenAIKey: () => process.env.OPENAI_API_KEY,
    rawBodyParser: express.raw,
    appContext: "A façade consultant dictating construction-phase site inspection notes (defects, observations, actions required and photo captions) about building envelopes, in Australian English.",
  });

  // Serve static public assets (logo etc.)
  app.use("/api/public", (req, res, next) => {
    const publicDir = path.join(process.cwd(), "public");
    const filePath = path.join(publicDir, path.basename(req.path));
    if (fs.existsSync(filePath)) {
      res.sendFile(filePath);
    } else {
      res.status(404).json({ message: "File not found" });
    }
  });

  // Serve uploaded photos
  app.use("/api/uploads", (req, res, next) => {
    const filePath = path.join(uploadDir, path.basename(req.path));
    if (fs.existsSync(filePath)) {
      res.sendFile(filePath);
    } else {
      res.status(404).json({ message: "File not found" });
    }
  });

  // === GLOBAL SETTINGS ===
  app.get("/api/global-settings", async (_req, res) => {
    res.json(getGlobalSettings());
  });

  app.post("/api/global-settings/work-types", async (req, res) => {
    addGlobalWorkType(req.body);
    res.json({ ok: true });
  });

  // Generic category library (shared across projects). Adding never overwrites an entry
  // with the same code; removing never touches a project that already uses the category.
  app.post("/api/global-settings/categories", async (req, res) => {
    const { code, label } = req.body ?? {};
    if (!String(code || "").trim() || !String(label || "").trim()) {
      return res.status(400).json({ message: "Code and label are required" });
    }
    const result = addToCategoryLibrary({ code, label });
    res.status(result.added ? 201 : 200).json(result);
  });

  app.delete("/api/global-settings/categories/:code", async (req, res) => {
    res.json(removeFromCategoryLibrary(String(req.params.code)));
  });

  // === PROJECTS ===
  app.get("/api/projects", async (_req, res) => {
    const projects = await storage.getProjects();
    res.json(projects);
  });

  app.get("/api/projects/:id", async (req, res) => {
    const id = Number(req.params.id);
    const project = await storage.getProject(id);
    if (!project) return res.status(404).json({ message: "Project not found" });
    // Attach SVR Stage 2 migration metadata so the UI can show the applied notice /
    // summary and decide whether to render legacy aliases.
    const appliedAtRow = sqlite.prepare(`SELECT value FROM meta WHERE key = ?`)
      .get(`uid_migration_applied_at_${id}`) as { value: string } | undefined;
    const appliedRow = sqlite.prepare(`SELECT value FROM meta WHERE key = ?`)
      .get(`uid_migration_applied_project_${id}`) as { value: string } | undefined;
    let uidMigrationSummary: any = null;
    if (appliedRow) { try { uidMigrationSummary = JSON.parse(appliedRow.value).summary ?? null; } catch {} }
    res.json({
      ...project,
      uidMigrationAppliedAt: appliedAtRow?.value ?? null,
      uidMigrationSummary,
    });
  });

  app.post("/api/projects", async (req, res) => {
    const parsed = insertProjectSchema.safeParse(req.body);
    if (!parsed.success) return res.status(400).json({ message: parsed.error.message });
    const project = await storage.createProject(parsed.data);
    res.status(201).json(project);
  });

  app.patch("/api/projects/:id", async (req, res) => {
    // The wording/feature version is fixed when a project is created (WP2).
    const { featureVersion: _ignored, ...patch } = req.body ?? {};
    // A project UID format's parts are the project's location dimensions.
    if (patch.uidFormat !== undefined) {
      const before = await storage.getProject(Number(req.params.id));
      const fmt = parseUidFormat(patch.uidFormat);
      if (fmt) patch.locationDimensions = JSON.stringify(fmt.parts.map((p) => p.key));
      else if (parseUidFormat((before as any)?.uidFormat)) patch.locationDimensions = JSON.stringify(["elevation", "drop", "level"]);
    }
    const project = await storage.updateProject(Number(req.params.id), patch);
    if (!project) return res.status(404).json({ message: "Project not found" });
    res.json(project);
  });

  app.delete("/api/projects/:id", async (req, res) => {
    await storage.deleteProject(Number(req.params.id));
    res.status(204).end();
  });

  // === CATEGORIES (project.categories JSON) ===
  app.get("/api/projects/:id/categories", async (req, res) => {
    const project = await storage.getProject(Number(req.params.id));
    if (!project) return res.status(404).json({ message: "Project not found" });
    let categories: any[] = [];
    try { categories = JSON.parse(project.categories || "[]"); } catch {}
    res.json(categories);
  });

  // PUT replaces the categories array. Any NEW code is auto-appended to BOTH export
  // profiles' categoryTreatments with treatment "itemise" (spec D2) so nothing silently vanishes.
  app.put("/api/projects/:id/categories", async (req, res) => {
    const id = Number(req.params.id);
    const project = await storage.getProject(id);
    if (!project) return res.status(404).json({ message: "Project not found" });
    const incoming = req.body;
    if (!Array.isArray(incoming)) return res.status(400).json({ message: "Body must be an array of categories" });
    // Sanitise: keep code/label/isDefault/inActionList only; require code+label.
    const categories = incoming
      .map((c: any) => ({
        code: String(c.code || "").trim(),
        label: String(c.label || "").trim(),
        ...(c.isDefault ? { isDefault: true } : {}),
        // WP8: explicit Action List choice (new projects). Absent = rule default.
        ...(typeof c.inActionList === "boolean" ? { inActionList: c.inActionList } : {}),
      }))
      .filter((c: any) => c.code && c.label);

    // Auto-append new codes to both profiles.
    let profiles: any = {};
    try { profiles = JSON.parse(project.exportProfiles || "{}"); } catch {}
    for (const key of ["contractor", "client"]) {
      if (!profiles[key]) profiles[key] = { filenameSuffix: key === "client" ? "Client" : "Contractor", categoryTreatments: [] };
      if (!Array.isArray(profiles[key].categoryTreatments)) profiles[key].categoryTreatments = [];
      const present = new Set(profiles[key].categoryTreatments.map((t: any) => t.code));
      for (const cat of categories) {
        if (!present.has(cat.code)) {
          profiles[key].categoryTreatments.push({ code: cat.code, treatment: "itemise" });
          present.add(cat.code);
        }
      }
    }

    const updated = await storage.updateProject(id, {
      categories: JSON.stringify(categories),
      exportProfiles: JSON.stringify(profiles),
    });
    let out: any[] = [];
    try { out = JSON.parse(updated?.categories || "[]"); } catch {}
    res.json(out);
  });

  // === EXPORT PROFILES (project.exportProfiles JSON) ===
  app.get("/api/projects/:id/export-profiles", async (req, res) => {
    const project = await storage.getProject(Number(req.params.id));
    if (!project) return res.status(404).json({ message: "Project not found" });
    let profiles: any = {};
    try { profiles = JSON.parse(project.exportProfiles || "{}"); } catch {}
    res.json(profiles);
  });

  // PUT replaces the export profiles. Also auto-syncs any project category not yet present
  // in a profile's treatment list (appended as "itemise") so the lists stay complete.
  app.put("/api/projects/:id/export-profiles", async (req, res) => {
    const id = Number(req.params.id);
    const project = await storage.getProject(id);
    if (!project) return res.status(404).json({ message: "Project not found" });
    const profiles = req.body;
    if (!profiles || typeof profiles !== "object") return res.status(400).json({ message: "Body must be an export-profiles object" });

    let categories: any[] = [];
    try { categories = JSON.parse(project.categories || "[]"); } catch {}
    const codes = categories.map((c: any) => c.code);
    for (const key of ["contractor", "client"]) {
      if (!profiles[key]) continue;
      if (!Array.isArray(profiles[key].categoryTreatments)) profiles[key].categoryTreatments = [];
      const present = new Set(profiles[key].categoryTreatments.map((t: any) => t.code));
      for (const code of codes) {
        if (!present.has(code)) {
          profiles[key].categoryTreatments.push({ code, treatment: "itemise" });
          present.add(code);
        }
      }
    }

    const updated = await storage.updateProject(id, { exportProfiles: JSON.stringify(profiles) });
    let out: any = {};
    try { out = JSON.parse(updated?.exportProfiles || "{}"); } catch {}
    res.json(out);
  });

  // === PROJECT STATUS — Narrative/Hold blocks ===
  app.get("/api/projects/:id/narrative-holds", async (req, res) => {
    const holds = await storage.getNarrativeHolds(Number(req.params.id));
    res.json(holds);
  });

  app.post("/api/projects/:id/narrative-holds", async (req, res) => {
    const projectId = Number(req.params.id);
    const now = new Date().toISOString();
    const body = req.body || {};
    const hold = await storage.createNarrativeHold({
      projectId,
      title: String(body.title ?? ""),
      body: String(body.body ?? ""),
      status: String(body.status ?? "Active"),
      dateRaised: body.dateRaised != null ? String(body.dateRaised) : "",
      dateLifted: body.dateLifted != null ? String(body.dateLifted) : null,
      figures: typeof body.figures === "string" ? body.figures : JSON.stringify(body.figures ?? []),
      audience: String(body.audience ?? "both"),
      sortOrder: Number.isFinite(Number(body.sortOrder)) ? Number(body.sortOrder) : 0,
      createdAt: now,
      updatedAt: now,
    });
    res.status(201).json(hold);
  });

  app.patch("/api/narrative-holds/:id", async (req, res) => {
    const body = req.body || {};
    const patch: any = { updatedAt: new Date().toISOString() };
    for (const k of ["title", "body", "status", "dateRaised", "dateLifted", "audience"]) {
      if (body[k] !== undefined) patch[k] = body[k] === null ? null : String(body[k]);
    }
    if (body.figures !== undefined) patch.figures = typeof body.figures === "string" ? body.figures : JSON.stringify(body.figures);
    if (body.sortOrder !== undefined) patch.sortOrder = Number(body.sortOrder);
    const hold = await storage.updateNarrativeHold(Number(req.params.id), patch);
    if (!hold) return res.status(404).json({ message: "Narrative hold not found" });
    res.json(hold);
  });

  app.delete("/api/narrative-holds/:id", async (req, res) => {
    await storage.deleteNarrativeHold(Number(req.params.id));
    res.status(204).end();
  });

  // === 2.2 BRACKET ACTION LIST (projects with bracket_actions on; GRC only) ===
  const BRACKET_CONDITIONS = ["Incomplete routing depth", "Required clearance not achieved", "Damage to bracket"];
  const BRACKET_STATUSES = ["Open", "Pending", "Closed"];
  const cleanPart = (v: unknown) => String(v ?? "").replace(/\s+/g, "").trim();
  const bracketRow = (r: any) => ({
    id: r.id, projectId: r.project_id, level: r.level, fin: r.fin, bracket: r.bracket,
    workType: r.work_type, condition: r.condition, consultantInspection: !!r.consultant_inspection,
    status: r.status, dateBy: r.date_by || "", closedAt: r.closed_at || null, createdAt: r.created_at, updatedAt: r.updated_at,
  });
  const listBracketActions = (projectId: number) =>
    (sqlite.prepare(`SELECT * FROM bracket_actions WHERE project_id = ?`).all(projectId) as any[])
      .map(bracketRow)
      .sort((a, b) => [a.level, a.fin, a.bracket].join("|").localeCompare([b.level, b.fin, b.bracket].join("|"), undefined, { numeric: true }));
  const validateBracket = (projectId: number, b: any, selfId?: number): string | null => {
    if (!b.level || !b.fin || !b.bracket) return "Enter the Level, Fin and Bracket";
    if (b.condition && !BRACKET_CONDITIONS.includes(b.condition)) return "Unknown observed condition";
    if (b.status && !BRACKET_STATUSES.includes(b.status)) return "Status must be Open, Pending or Closed";
    const dup = sqlite.prepare(`SELECT id FROM bracket_actions WHERE project_id = ? AND level = ? AND fin = ? AND bracket = ? AND id != ?`)
      .get(projectId, b.level, b.fin, b.bracket, selfId ?? -1);
    if (dup) return "That bracket is already in the Action List";
    return null;
  };

  app.get("/api/projects/:id/bracket-actions", (req, res) => {
    res.json(listBracketActions(Number(req.params.id)));
  });

  app.post("/api/projects/:id/bracket-actions", async (req, res) => {
    const projectId = Number(req.params.id);
    const project: any = await storage.getProject(projectId);
    if (!project?.bracketActions) return res.status(400).json({ message: "The Bracket Action List isn't enabled for this project" });
    const body = req.body || {};
    const b = {
      level: cleanPart(body.level), fin: cleanPart(body.fin), bracket: cleanPart(body.bracket).toUpperCase(),
      condition: String(body.condition ?? ""), status: String(body.status ?? "Open"),
    };
    const err = validateBracket(projectId, b);
    if (err) return res.status(400).json({ message: err });
    const now = new Date().toISOString();
    const info = sqlite.prepare(`INSERT INTO bracket_actions (project_id, level, fin, bracket, work_type, condition, consultant_inspection, status, date_by, closed_at, created_at, updated_at)
      VALUES (?, ?, ?, ?, 'SLT', ?, ?, ?, ?, ?, ?, ?)`)
      .run(projectId, b.level, b.fin, b.bracket, b.condition, body.consultantInspection ? 1 : 0, b.status, String(body.dateBy ?? ""), b.status === "Closed" ? now : null, now, now);
    res.status(201).json(bracketRow(sqlite.prepare(`SELECT * FROM bracket_actions WHERE id = ?`).get(info.lastInsertRowid)));
  });

  app.patch("/api/bracket-actions/:id", (req, res) => {
    const id = Number(req.params.id);
    const cur: any = sqlite.prepare(`SELECT * FROM bracket_actions WHERE id = ?`).get(id);
    if (!cur) return res.status(404).json({ message: "Row not found" });
    const body = req.body || {};
    const next = {
      level: body.level !== undefined ? cleanPart(body.level) : cur.level,
      fin: body.fin !== undefined ? cleanPart(body.fin) : cur.fin,
      bracket: body.bracket !== undefined ? cleanPart(body.bracket).toUpperCase() : cur.bracket,
      condition: body.condition !== undefined ? String(body.condition ?? "") : cur.condition,
      status: body.status !== undefined ? String(body.status) : cur.status,
      consultant: body.consultantInspection !== undefined ? (body.consultantInspection ? 1 : 0) : cur.consultant_inspection,
      dateBy: body.dateBy !== undefined ? String(body.dateBy ?? "") : cur.date_by,
    };
    const err = validateBracket(cur.project_id, next, id);
    if (err) return res.status(400).json({ message: err });
    const nowIso = new Date().toISOString();
    const closedAt = next.status === "Closed" ? (cur.status === "Closed" ? (cur.closed_at || nowIso) : nowIso) : null;
    sqlite.prepare(`UPDATE bracket_actions SET level = ?, fin = ?, bracket = ?, condition = ?, status = ?, consultant_inspection = ?, date_by = ?, closed_at = ?, updated_at = ? WHERE id = ?`)
      .run(next.level, next.fin, next.bracket, next.condition, next.status, next.consultant, next.dateBy, closedAt, nowIso, id);
    res.json(bracketRow(sqlite.prepare(`SELECT * FROM bracket_actions WHERE id = ?`).get(id)));
  });

  app.delete("/api/bracket-actions/:id", (req, res) => {
    sqlite.prepare(`DELETE FROM bracket_actions WHERE id = ?`).run(Number(req.params.id));
    res.status(204).end();
  });

  // === 2.2 BRACKET RECORD REVIEW (projects with bracket_actions on; GRC only) ===
  // Contractor bracket records reviewed (desktop review) and the outcome. Rows marked
  // "Requires rectification" are expected to be added to the Bracket Action List.
  const REVIEW_OUTCOMES = ["Acceptable", "Requires rectification"];
  const reviewRow = (r: any) => ({
    id: r.id, projectId: r.project_id, level: r.level, bracket: r.bracket,
    dateSubmitted: r.date_submitted || "", outcome: r.outcome || "", reportId: r.report_id ?? null,
    createdAt: r.created_at, updatedAt: r.updated_at,
  });
  // "14-B" / "14.B" / "14 B" / "14B" -> fin 14, bracket B (matches the client's parseReviewBracket).
  const splitReviewBracket = (text: string) => {
    const m = /^(\d+)\s*[-.\s]?\s*([A-Z]+)$/.exec(String(text || "").trim().toUpperCase());
    return m ? { fin: m[1], bracket: m[2] } : { fin: "", bracket: "" };
  };
  // 2.2 rows for one inspection: the reviews recorded for it, plus earlier "Requires
  // rectification" reviews whose Bracket Action List item was not closed before this
  // inspection started (no item yet, still Open/Pending, or closed during this inspection).
  // Acceptable reviews from earlier inspections are archived and never repeat.
  const bracketReviewsForInspection = (projectId: number, reportId: number, sortedReports: { id: number; createdAt: string }[]) => {
    const idx = sortedReports.findIndex((r) => r.id === reportId);
    const start = idx >= 0 ? sortedReports[idx].createdAt : "";
    const earlier = new Set(sortedReports.slice(0, Math.max(idx, 0)).map((r) => r.id));
    const actions = listBracketActions(projectId);
    const stillOpen = (rv: any) => {
      const { fin, bracket } = splitReviewBracket(rv.bracket);
      const a = fin && bracket ? actions.find((x: any) => x.level === rv.level && x.fin === fin && x.bracket === bracket) : null;
      if (!a) return true;
      if (a.status !== "Closed") return true;
      return !!a.closedAt && a.closedAt >= start;
    };
    return listBracketReviews(projectId).filter((rv: any) =>
      rv.reportId === reportId ||
      (rv.reportId != null && earlier.has(rv.reportId) && rv.outcome === "Requires rectification" && stillOpen(rv)));
  };
  // The latest inspection in a project (the one a new review belongs to).
  const latestReportId = (projectId: number): number | null => {
    const r: any = sqlite.prepare(`SELECT id FROM reports WHERE project_id = ? ORDER BY created_at DESC, id DESC LIMIT 1`).get(projectId);
    return r ? r.id : null;
  };
  const listBracketReviews = (projectId: number) =>
    (sqlite.prepare(`SELECT * FROM bracket_reviews WHERE project_id = ? ORDER BY created_at DESC, id DESC`).all(projectId) as any[]).map(reviewRow);
  const cleanText = (v: unknown) => String(v ?? "").replace(/\s+/g, " ").trim();
  const validateReview = (r: any): string | null => {
    if (!r.level || !r.bracket) return "Enter the Level and Bracket";
    if (r.outcome && !REVIEW_OUTCOMES.includes(r.outcome)) return "Outcome must be Acceptable or Requires rectification";
    if (r.dateSubmitted && !/^\d{4}-\d{2}-\d{2}$/.test(r.dateSubmitted)) return "Date submitted must be a date";
    return null;
  };

  app.get("/api/projects/:id/bracket-reviews", (req, res) => {
    res.json(listBracketReviews(Number(req.params.id)));
  });

  app.post("/api/projects/:id/bracket-reviews", async (req, res) => {
    const projectId = Number(req.params.id);
    const project: any = await storage.getProject(projectId);
    if (!project?.bracketActions) return res.status(400).json({ message: "The Bracket Record Review isn't enabled for this project" });
    const body = req.body || {};
    const r = {
      level: cleanPart(body.level), bracket: cleanText(body.bracket).toUpperCase(),
      dateSubmitted: String(body.dateSubmitted ?? ""), outcome: String(body.outcome ?? ""),
    };
    const err = validateReview(r);
    if (err) return res.status(400).json({ message: err });
    const reportId = latestReportId(projectId);
    if (reportId == null) return res.status(400).json({ message: "Start an inspection before recording bracket reviews" });
    const now = new Date().toISOString();
    const info = sqlite.prepare(`INSERT INTO bracket_reviews (project_id, level, bracket, date_submitted, outcome, report_id, created_at, updated_at) VALUES (?, ?, ?, ?, ?, ?, ?, ?)`)
      .run(projectId, r.level, r.bracket, r.dateSubmitted, r.outcome, reportId, now, now);
    res.status(201).json(reviewRow(sqlite.prepare(`SELECT * FROM bracket_reviews WHERE id = ?`).get(info.lastInsertRowid)));
  });

  app.patch("/api/bracket-reviews/:id", (req, res) => {
    const id = Number(req.params.id);
    const cur: any = sqlite.prepare(`SELECT * FROM bracket_reviews WHERE id = ?`).get(id);
    if (!cur) return res.status(404).json({ message: "Row not found" });
    const body = req.body || {};
    const next = {
      level: body.level !== undefined ? cleanPart(body.level) : cur.level,
      bracket: body.bracket !== undefined ? cleanText(body.bracket).toUpperCase() : cur.bracket,
      dateSubmitted: body.dateSubmitted !== undefined ? String(body.dateSubmitted ?? "") : (cur.date_submitted || ""),
      outcome: body.outcome !== undefined ? String(body.outcome ?? "") : cur.outcome,
    };
    const err = validateReview(next);
    if (err) return res.status(400).json({ message: err });
    sqlite.prepare(`UPDATE bracket_reviews SET level = ?, bracket = ?, date_submitted = ?, outcome = ?, updated_at = ? WHERE id = ?`)
      .run(next.level, next.bracket, next.dateSubmitted, next.outcome, new Date().toISOString(), id);
    res.json(reviewRow(sqlite.prepare(`SELECT * FROM bracket_reviews WHERE id = ?`).get(id)));
  });

  app.delete("/api/bracket-reviews/:id", (req, res) => {
    sqlite.prepare(`DELETE FROM bracket_reviews WHERE id = ?`).run(Number(req.params.id));
    res.status(204).end();
  });

  // === PROJECT STATUS — Program/Schedule (single per project, upsert) ===
  app.get("/api/projects/:id/program-schedule", async (req, res) => {
    const prog = await storage.getProgramSchedule(Number(req.params.id));
    res.json(prog ?? null);
  });

  app.put("/api/projects/:id/program-schedule", async (req, res) => {
    const projectId = Number(req.params.id);
    const body = req.body || {};
    const patch: any = {};
    for (const k of ["programImageFilename", "asAtDate", "varianceText", "projectedCompletion", "statusNarrative", "audience"]) {
      if (body[k] !== undefined) patch[k] = body[k] === null ? null : String(body[k]);
    }
    const prog = await storage.upsertProgramSchedule(projectId, patch);
    res.json(prog);
  });

  // === PROJECT STATUS — Stage Progress Map (single per project, upsert) ===
  app.get("/api/projects/:id/stage-progress-map", async (req, res) => {
    const map = await storage.getStageProgressMap(Number(req.params.id));
    res.json(map ?? null);
  });

  app.put("/api/projects/:id/stage-progress-map", async (req, res) => {
    const projectId = Number(req.params.id);
    const body = req.body || {};
    const patch: any = {};
    if (body.planImageFilename !== undefined) patch.planImageFilename = body.planImageFilename === null ? null : String(body.planImageFilename);
    if (body.audience !== undefined) patch.audience = String(body.audience);
    if (body.stages !== undefined) patch.stages = typeof body.stages === "string" ? body.stages : JSON.stringify(body.stages);
    const map = await storage.upsertStageProgressMap(projectId, patch);
    res.json(map);
  });

  // === PROJECT STATUS — image upload (reuses /uploads). Returns {filename}. ===
  app.post("/api/projects/:id/status-images", upload.single("image"), async (req, res) => {
    if (!req.file) return res.status(400).json({ message: "No image uploaded" });
    res.status(201).json({ filename: req.file.filename });
  });

  // === PROJECT INSTRUCTIONS (WP6, new projects only) ===
  const instructionProject = async (projectId: number, res: any) => {
    const project = await storage.getProject(projectId);
    if (!project) { res.status(404).json({ message: "Project not found" }); return null; }
    if ((project.featureVersion ?? 1) < 2) {
      res.status(400).json({ message: "Project Instructions are only available in projects created after this feature was added." });
      return null;
    }
    return project;
  };
  const withLabels = (project: any, i: any) => ({ ...i, workTypeLabels: i.workTypes.map((c: string) => labelForWorkType(project, c)) });

  app.get("/api/projects/:id/instructions", async (req, res) => {
    const project = await storage.getProject(Number(req.params.id));
    if (!project) return res.status(404).json({ message: "Project not found" });
    if ((project.featureVersion ?? 1) < 2) return res.json([]);
    res.json(listInstructions(project.id).map((i) => withLabels(project, i)));
  });

  app.post("/api/projects/:id/instructions", async (req, res) => {
    const project = await instructionProject(Number(req.params.id), res);
    if (!project) return;
    const body = req.body ?? {};
    const err = validateInstruction(body, false);
    if (err) return res.status(400).json({ message: err });
    if (body.reportId != null) {
      const report = await storage.getReport(Number(body.reportId));
      if (!report || report.projectId !== project.id) return res.status(400).json({ message: "Inspection not found in this project" });
    }
    const created = createInstruction(project.id, {
      reportId: body.reportId != null ? Number(body.reportId) : null,
      workTypes: body.workTypes, observation: body.observation, actionRequired: body.actionRequired,
      responsibility: body.responsibility, dateIssued: body.dateIssued,
    });
    res.status(201).json(withLabels(project, created));
  });

  app.get("/api/instructions/:id", async (req, res) => {
    const ins = getInstruction(Number(req.params.id));
    if (!ins) return res.status(404).json({ message: "Instruction not found" });
    const project = await storage.getProject(ins.projectId);
    res.json({ ...withLabels(project, ins), history: getInstructionHistory(ins.id) });
  });

  app.patch("/api/instructions/:id", async (req, res) => {
    const ins = getInstruction(Number(req.params.id));
    if (!ins) return res.status(404).json({ message: "Instruction not found" });
    const project = await instructionProject(ins.projectId, res);
    if (!project) return;
    const body = req.body ?? {};
    const patch: any = {};
    for (const k of ["workTypes", "observation", "actionRequired", "responsibility", "dateIssued", "status"]) {
      if (body[k] !== undefined) patch[k] = body[k];
    }
    const err = validateInstruction(patch, true);
    if (err) return res.status(400).json({ message: err });
    const updated = updateInstruction(ins.id, patch)!;
    res.json({ ...withLabels(project, updated), history: getInstructionHistory(ins.id) });
  });

  app.delete("/api/instructions/:id", async (req, res) => {
    const ins = getInstruction(Number(req.params.id));
    if (!ins) return res.status(404).json({ message: "Instruction not found" });
    for (const p of ins.photos) {
      for (const dir of [uploadDir, thumbDir]) {
        const f = path.join(dir, p.filename);
        try { if (fs.existsSync(f)) fs.unlinkSync(f); } catch {}
      }
    }
    deleteInstruction(ins.id);
    res.status(204).end();
  });

  // Optional photos (kept with the instruction; the report table is text only).
  app.post("/api/instructions/:id/photos", upload.single("photo"), async (req, res) => {
    const ins = getInstruction(Number(req.params.id));
    if (!req.file) return res.status(400).json({ message: "No file uploaded" });
    if (!ins) return res.status(404).json({ message: "Instruction not found" });
    const origPath = path.join(uploadDir, req.file.filename);
    try {
      const tmpPath = `${origPath}.resized.tmp`;
      await sharp(origPath).resize(2000, 2000, { fit: "inside", withoutEnlargement: true }).jpeg({ quality: 82 }).toFile(tmpPath);
      fs.renameSync(tmpPath, origPath);
    } catch (err) {
      console.warn("Instruction photo resize failed; keeping raw upload:", err);
    }
    try {
      await sharp(origPath).resize(800, 600, { fit: "inside", withoutEnlargement: true }).jpeg({ quality: 70 }).toFile(path.join(thumbDir, req.file.filename));
    } catch {}
    const updated = setInstructionPhotos(ins.id, [...ins.photos, { filename: req.file.filename, caption: req.body.caption || null }]);
    res.status(201).json(updated);
  });

  app.delete("/api/instructions/:id/photos/:filename", async (req, res) => {
    const ins = getInstruction(Number(req.params.id));
    if (!ins) return res.status(404).json({ message: "Instruction not found" });
    const name = path.basename(String(req.params.filename));
    if (!ins.photos.some((p) => p.filename === name)) return res.status(404).json({ message: "Photo not found" });
    for (const dir of [uploadDir, thumbDir]) {
      const f = path.join(dir, name);
      try { if (fs.existsSync(f)) fs.unlinkSync(f); } catch {}
    }
    res.json(setInstructionPhotos(ins.id, ins.photos.filter((p) => p.filename !== name)));
  });

  // === REPORTS ===
  app.get("/api/projects/:projectId/reports", async (req, res) => {
    const reports = await storage.getReportsByProject(Number(req.params.projectId));
    res.json(reports);
  });

  app.get("/api/reports/:id", async (req, res) => {
    const report = await storage.getReport(Number(req.params.id));
    if (!report) return res.status(404).json({ message: "Report not found" });
    res.json(report);
  });

  // Inspection to-do list. The list is a snapshot written when the inspection starts, so
  // GET only reads it back — it never recomputes, which is what keeps it stable during a visit.
  // The live status of each linked record is attached for display so a to-do can show that its
  // record has since been completed without the snapshot itself being rewritten.
  app.get("/api/reports/:id/todos", async (req, res) => {
    const reportId = Number(req.params.id);
    const report = await storage.getReport(reportId);
    if (!report) return res.status(404).json({ message: "Report not found" });

    const todos = storage.getInspectionTodos(reportId);
    const projectDefects = await storage.getDefectsByProject(report.projectId);
    const byId = new Map(projectDefects.map((d) => [d.id, d]));

    const items = todos.map((t) => {
      const live = byId.get(t.defectId);
      return {
        ...t,
        liveStatus: live?.status ?? null,
        // Where the form link should point. A stranded item is opened in ITS OWN inspection;
        // the form's own banner then offers to carry it into the current one, so the choice
        // to amend an issued report stays explicit.
        linkReportId: t.groupKey === "stranded" ? (t.sourceReportId ?? reportId) : reportId,
      };
    });

    // Bracket Action List rows (GRC): open items from the desktop review of contractor
    // records. Live, not part of the snapshot: Open/Pending are outstanding, Closed is done.
    const project: any = await storage.getProject(report.projectId);
    const bracketItems = project?.bracketActions
      ? listBracketActions(report.projectId).map((b) => {
          const fmt = parseUidFormat(project.uidFormat);
          const uid = fmt ? renderUid(fmt, { level: b.level, fin: b.fin, bracket: b.bracket }) : `${b.level}.${b.fin}-${b.bracket}`;
          return {
            id: -b.id, reportId, defectId: 0, bracketActionId: b.id, uid, groupKey: "records",
            recordType: "bracket", comment: b.condition || "", actionText: "",
            dueDate: b.dateBy || null, assignedTo: null, sourceReportId: null, sourceInspectionNumber: null,
            doneAt: b.status === "Closed" ? (b.closedAt || b.updatedAt) : null,
            doneReason: b.status === "Closed" ? "closed" : null,
            liveStatus: null, linkReportId: reportId,
            bracketStatus: b.status, consultantInspection: b.consultantInspection,
          };
        })
      : [];
    const all = [...items, ...bracketItems];

    res.json({
      reportId,
      inspectionNumber: report.inspectionNumber,
      inspectionDate: report.inspectionDate,
      generated: todos.length > 0,
      total: all.length,
      done: all.filter((i: any) => i.doneAt).length,
      items: all,
    });
  });

  // Generate (or rebuild) the list for an inspection that already exists. Dry-run by default
  // in the house style: only {"dryRun": false} writes. force: true clears an existing list,
  // which discards its ticks, so it is never the default.
  app.post("/api/reports/:id/todos/generate", async (req, res) => {
    const reportId = Number(req.params.id);
    const report = await storage.getReport(reportId);
    if (!report) return res.status(404).json({ message: "Report not found" });

    const dryRun = req.body?.dryRun !== false;
    const force = req.body?.force === true;

    const existing = storage.getInspectionTodos(reportId);
    if (dryRun) {
      const preview = storage.previewInspectionTodos(reportId);
      const willWrite = existing.length === 0 || force;
      return res.json({
        dryRun: true,
        alreadyGenerated: existing.length > 0,
        existingCount: existing.length,
        wouldCreate: willWrite ? preview.length : 0,
        message: willWrite
          ? "No list exists yet; post {\"dryRun\": false} to generate it."
          : "A list already exists for this inspection; pass force to rebuild it (ticks are lost).",
        sample: preview.slice(0, 25),
      });
    }

    const result = storage.buildInspectionTodos(reportId, { force });
    res.json({
      dryRun: false,
      created: result.created,
      skipped: result.skipped,
      total: result.items.length,
      sample: result.items.slice(0, 25),
    });
  });

  app.post("/api/projects/:projectId/reports", async (req, res) => {
    const projectId = Number(req.params.projectId);
    const data = { ...req.body, projectId, createdAt: new Date().toISOString() };
    const parsed = insertReportSchema.safeParse(data);
    if (!parsed.success) return res.status(400).json({ message: parsed.error.message });
    const report = await storage.createReport(parsed.data);
    res.status(201).json(report);
  });

  app.patch("/api/reports/:id", async (req, res) => {
    const report = await storage.updateReport(Number(req.params.id), req.body);
    if (!report) return res.status(404).json({ message: "Report not found" });
    res.json(report);
  });

  app.delete("/api/reports/:id", async (req, res) => {
    await storage.deleteReport(Number(req.params.id));
    removeChecklistFiles(deleteChecklistForReport(Number(req.params.id)));
    res.status(204).end();
  });

  // Start the next inspection from a source report. Metadata (number/date/locations/
  // attendees/elevations) is set ONCE here. Clones only status='open' defects.
  app.post("/api/reports/:id/start-next-inspection", async (req, res) => {
    try {
      const { inspectionNumber, inspectionDate, locationsCovered, attendees, inspector, elevations } = req.body;
      if (inspectionNumber === undefined || inspectionNumber === null || String(inspectionNumber).trim() === "") {
        return res.status(400).json({ message: "inspectionNumber is required" });
      }
      const newReport = await storage.startNextInspection(Number(req.params.id), {
        inspectionNumber: String(inspectionNumber),
        inspectionDate: inspectionDate || new Date().toISOString().split("T")[0],
        locationsCovered: locationsCovered != null ? String(locationsCovered) : undefined,
        attendees: attendees != null ? (typeof attendees === "string" ? attendees : JSON.stringify(attendees)) : undefined,
        inspector: inspector != null ? String(inspector) : undefined,
        elevations: elevations != null ? (typeof elevations === "string" ? elevations : JSON.stringify(elevations)) : undefined,
      });
      res.status(201).json(newReport);
    } catch (err: any) {
      res.status(400).json({ message: err.message });
    }
  });

  // === DEFECTS ===
  app.get("/api/projects/:projectId/defects", async (req, res) => {
    const defects = await storage.getDefectsByProject(Number(req.params.projectId));
    res.json(defects);
  });

  app.get("/api/reports/:reportId/defects", async (req, res) => {
    const defects = await storage.getDefectsByReport(Number(req.params.reportId));
    res.json(defects);
  });

  // Lookup defect by UID within a project (for deep-linking from external apps)
  app.get("/api/projects/:projectId/defects/by-uid/:uid", async (req, res) => {
    const defect = await storage.getDefectByUid(Number(req.params.projectId), req.params.uid);
    if (!defect) return res.status(404).json({ message: "Defect not found" });
    res.json(defect);
  });

  app.get("/api/defects/:id", async (req, res) => {
    const defect = await storage.getDefect(Number(req.params.id));
    if (!defect) return res.status(404).json({ message: "Defect not found" });
    res.json(await enrichDefect(defect));
  });

  app.post("/api/projects/:projectId/defects", async (req, res) => {
    try {
      const projectId = Number(req.params.projectId);
      const uidFmt = parseUidFormat((await storage.getProject(projectId) as any)?.uidFormat);
      const uidPrefix = req.body.uidPrefix;
      if (!uidPrefix && !uidFmt) return res.status(400).json({ message: "UID prefix (drop-level-worktype) is required" });
      const reportIdVal = req.body.reportId ? Number(req.body.reportId) : null;

      // WP5: an observation with no action needed is a note. It gets a Note-{insp}-{nn}
      // reference instead of a UID. Only projects created after WP2 offer notes.
      const wantsNote = req.body.actionNeeded === false && (req.body.recordType || "defect") === "observation";
      if (wantsNote) {
        const project = await storage.getProject(projectId);
        if (Number((project as any)?.featureVersion ?? 1) < 2) {
          return res.status(400).json({ message: "No-action notes are only available in projects created after this feature was added" });
        }
        if (!reportIdVal) return res.status(400).json({ message: "A note must belong to an inspection" });
      }
      req.body.actionNeeded = !wantsNote;

      // Formatted project: the UID is the rendered pattern of the location parts.
      let fmtUid = "";
      if (uidFmt) {
        const parts = uidFormatParts(uidFmt, req.body.locationStructured);
        req.body.locationStructured = JSON.stringify(parts);
        req.body.elevationCode = null;
        req.body.dropCode = null;
        req.body.levelCode = null;
        req.body.seqNumber = null;
        if (!wantsNote) {
          fmtUid = renderUid(uidFmt, uidValues(parts, req.body.workTypeCode));
          if (!fmtUid) return res.status(400).json({ message: uidFormatMissingMessage(uidFmt) });
        }
      }

      // Use the client-provided UID if they set a custom number, otherwise auto-generate
      const uid = wantsNote
        ? nextNoteRef(reportIdVal!)
        : fmtUid || (req.body.uidOverride || await storage.getNextDefectUid(projectId, uidPrefix));

      // Check for duplicate UID within the same report (not project-wide, since copies share UIDs)
      if (reportIdVal && !wantsNote) {
        const existingInReport = await storage.getDefectsByReport(reportIdVal);
        const duplicate = existingInReport.find((d) => d.uid === uid);
        if (duplicate) {
          if (uidFmt) return res.status(400).json({ message: uidFormatDuplicateMessage(uid) });
          return res.status(400).json({ message: `UID "${uid}" is already in use in this report. Please change the Number field.` });
        }
      }

      const { uidPrefix: _removed, uidOverride: _removed2, ...rest } = req.body;
      const recordType = rest.recordType || "defect";
      const reportId = rest.reportId != null && !isNaN(Number(rest.reportId)) ? Number(rest.reportId) : null;
      const data = { ...rest, projectId, uid, recordType, reportId };
      const parsed = insertDefectSchema.safeParse(data);
      if (!parsed.success) return res.status(400).json({ message: parsed.error.message });
      const defect = await storage.createDefect(parsed.data);
      res.status(201).json(defect);
    } catch (err: any) {
      console.error("Error creating defect:", err);
      res.status(500).json({ message: err.message || "Failed to create defect" });
    }
  });

  app.patch("/api/defects/:id", async (req, res) => {
    const requestedId = Number(req.params.id);

    // contextReportId is the inspection the user is working in, which is not always the
    // inspection the row belongs to: the elevation drawing keeps pins for items that were
    // closed several inspections ago. Amending such a record from the current inspection
    // must make it live there rather than silently rewriting an issued report, so the row
    // is carried forward first and the amendment is applied to the carried-forward copy.
    // Absent or older contextReportId means the user is deliberately in that older
    // inspection, and the row is edited in place as before.
    const { contextReportId, ...updates } = req.body ?? {};

    let defectId = requestedId;
    let carriedForward = false;
    let carriedForwardFrom: number | null = null;

    const requested = await storage.getDefect(requestedId);
    if (!requested) return res.status(404).json({ message: "Defect not found" });

    const ctxReportId = Number(contextReportId);
    // Notes are never carried forward (WP5): they are edited in place in their own inspection.
    if (Number.isFinite(ctxReportId) && requested.reportId !== ctxReportId && !isNoteRecord(requested)) {
      const cf = await storage.carryForwardDefect(requestedId, ctxReportId);
      if (cf && cf.defect.id !== requestedId) {
        defectId = cf.defect.id;
        carriedForward = cf.created;
        carriedForwardFrom = requested.reportId ?? null;
      }
    }

    // Capture history BEFORE applying the update
    const existing = await storage.getDefect(defectId);
    if (!existing) return res.status(404).json({ message: "Defect not found" });

    // Formatted project: keep location parts tidy and rebuild the UID from them.
    const patchFmt = parseUidFormat((await storage.getProject(existing.projectId) as any)?.uidFormat);
    const patchWorkType = updates.workTypeCode !== undefined ? updates.workTypeCode : existing.workTypeCode;
    if (patchFmt && (updates.locationStructured !== undefined || updates.uid !== undefined || updates.workTypeCode !== undefined)) {
      const parts = uidFormatParts(patchFmt, updates.locationStructured !== undefined ? updates.locationStructured : existing.locationStructured);
      updates.locationStructured = JSON.stringify(parts);
      updates.elevationCode = null;
      updates.dropCode = null;
      updates.levelCode = null;
      updates.seqNumber = null;
      const rendered = renderUid(patchFmt, uidValues(parts, patchWorkType));
      if (rendered) updates.uid = rendered; else delete updates.uid;
    }

    // WP5: work out whether the record is (or becomes) a note, and give it the right reference.
    // The server owns the reference so the form can never overwrite a Note-12-03 with a UID.
    {
      const wasNote = isNoteRecord(existing);
      const nextType = updates.recordType ?? existing.recordType;
      let nextAction = updates.actionNeeded !== undefined ? updates.actionNeeded !== false : !wasNote;
      if (nextType !== "observation") nextAction = true; // defects always need action
      const willBeNote = nextType === "observation" && !nextAction;
      if (willBeNote && !wasNote) {
        const project = await storage.getProject(existing.projectId);
        if (Number((project as any)?.featureVersion ?? 1) < 2) {
          return res.status(400).json({ message: "No-action notes are only available in projects created after this feature was added" });
        }
        if (!existing.reportId) return res.status(400).json({ message: "A note must belong to an inspection" });
        if (hasEarlierCopies(existing)) {
          return res.status(400).json({ message: "This record continues from an earlier inspection, so it can't become a note. Mark it complete instead." });
        }
        updates.uid = nextNoteRef(existing.reportId);
        updates.categoryCode = null;
      } else if (willBeNote && wasNote) {
        delete updates.uid; // keep the note's reference
      } else if (!willBeNote && wasNote) {
        // No -> Yes: assign a full UID from the record's location parts.
        if (patchFmt) {
          const parts = uidFormatParts(patchFmt, updates.locationStructured !== undefined ? updates.locationStructured : existing.locationStructured);
          const fuid = renderUid(patchFmt, uidValues(parts, patchWorkType));
          if (!fuid) return res.status(400).json({ message: uidFormatMissingMessage(patchFmt) });
          const inRep = existing.reportId ? await storage.getDefectsByReport(existing.reportId) : [];
          if (inRep.some((d) => d.id !== existing.id && d.uid === fuid)) {
            return res.status(400).json({ message: uidFormatDuplicateMessage(fuid) });
          }
          updates.uid = fuid;
        } else {
        const part = (k: string) => (updates[k] !== undefined ? updates[k] : (existing as any)[k]) || "";
        const prefix = [part("elevationCode"), part("dropCode"), part("levelCode"), part("workTypeCode")].filter(Boolean).join("-");
        const inReport = existing.reportId ? await storage.getDefectsByReport(existing.reportId) : [];
        const taken = (u: string) => inReport.some((d) => d.id !== existing.id && d.uid === u)
          || !!sqlite.prepare("SELECT 1 FROM defects WHERE project_id = ? AND uid = ? AND id != ? LIMIT 1").get(existing.projectId, u, existing.id);
        let uid = typeof updates.uid === "string" && updates.uid && !updates.uid.startsWith("Note-") ? updates.uid : "";
        if (!uid || taken(uid)) {
          if (!prefix) return res.status(400).json({ message: "Pick a work type so the record can be given a UID" });
          let n = 1;
          do { uid = `${prefix}-${String(n).padStart(2, "0")}`; n++; } while (taken(uid));
        }
        updates.uid = uid;
        }
      } else if (patchFmt && !willBeNote && typeof updates.uid === "string" && updates.uid !== existing.uid && existing.reportId) {
        // Moving a formatted record onto a place that already has a record in this inspection.
        const inRep = await storage.getDefectsByReport(existing.reportId);
        if (inRep.some((d) => d.id !== existing.id && d.uid === updates.uid)) {
          return res.status(400).json({ message: uidFormatDuplicateMessage(updates.uid) });
        }
      }
      if (updates.actionNeeded !== undefined || nextType !== existing.recordType || wasNote !== willBeNote) {
        updates.actionNeeded = !willBeNote;
      }
    }

    const now = new Date().toISOString();
    // Autosave sends a PATCH after every pause in typing. Keep one "previous wording"
    // row per inspection (the wording before this inspection's first change; it drives
    // the "Observation amended" marker) instead of one row per save.
    const obsLoggedHere = existing.reportId != null && (await storage.getObservationHistory(defectId)).some((h) => h.reportId === existing.reportId);
    const actLoggedHere = existing.reportId != null && (await storage.getActionHistory(defectId)).some((h) => h.reportId === existing.reportId);
    if (updates.comment !== undefined && updates.comment !== existing.comment && existing.comment?.trim() && !obsLoggedHere) {
      await storage.createObservationHistory({
        defectId,
        reportId: existing.reportId!,
        text: existing.comment,
        createdAt: now,
      });
    }
    if (updates.actionRequired !== undefined && updates.actionRequired !== existing.actionRequired && existing.actionRequired?.trim() && !actLoggedHere) {
      await storage.createActionHistory({
        defectId,
        reportId: existing.reportId!,
        text: existing.actionRequired,
        createdAt: now,
      });
    }

    // Track status changes
    if (updates.status !== undefined && updates.status !== existing.status) {
      await storage.createStatusHistory({
        defectId,
        oldStatus: existing.status,
        newStatus: updates.status,
        reportId: existing.reportId,
        createdAt: now,
      });
    }

    const defect = await storage.updateDefect(defectId, updates);
    if (!defect) return res.status(404).json({ message: "Defect not found" });

    // Sync markers when uid or status changes. existing.uid is the pre-update value and
    // is what the markers still hold, so it has to be the match key on a rename.
    const markerUpdates: Record<string, string> = {};
    if (updates.uid) markerUpdates.defectUid = updates.uid;
    if (updates.status) markerUpdates.status = updates.status;
    if (Object.keys(markerUpdates).length > 0) {
      await storage.updateMarkersByDefectId(defect.id, markerUpdates, existing.uid);
    }

    // Tick off any inspection to-do pointing at this record. Only user-facing fields count:
    // the AI action-summary regeneration also PATCHes defects, and a background job must not
    // be able to tick items the inspector never looked at.
    const TODO_FIELDS = [
      "comment", "actionRequired", "status", "dateClosed", "dueDate", "assignedTo",
      "categoryCode", "recordType", "verificationMethod", "verificationPerson", "audience",
    ];
    let todosClosed = 0;
    if (TODO_FIELDS.some((f) => (updates as Record<string, unknown>)[f] !== undefined)) {
      try {
        const reason = updates.status && updates.status !== "open" ? "completed" : "updated";
        todosClosed = storage.markInspectionTodosDone(defect.id, reason);
      } catch (err) {
        console.error("[patch defect] to-do tick-off failed for defect", defect.id, err);
      }
    }

    // carriedForward tells the client the amendment landed on a different row, so it can
    // redirect to it instead of continuing to edit the historical record.
    res.json({ ...defect, carriedForward, carriedForwardFrom, todosClosed });
  });

  // ===================== §2.2 — AI ACTION SUMMARY =====================
  // Build the four canonical inputs (observation, actionRequired, category label,
  // work-type label) from a defect + project + global settings. The category
  // code and work-type code are resolved to human labels where possible because
  // raw codes are meaningless to the model. The SAME resolved strings are then
  // both prompted AND hashed (in buildActionSummaryInput) so the hash invariant
  // (hash inputs ≡ prompt inputs) holds.
  async function buildActionSummaryInputsForDefect(defect: any): Promise<ActionSummaryInputs> {
    let categoryLabel = "";
    let workTypeLabel = "";
    try {
      const project = await storage.getProject(defect.projectId);
      if (project) {
        if (defect.categoryCode) {
          try {
            const cats: Array<{ code: string; label: string }> = JSON.parse(project.categories || "[]");
            const hit = cats.find((c) => c.code === defect.categoryCode);
            categoryLabel = hit?.label || defect.categoryCode || "";
          } catch {
            categoryLabel = defect.categoryCode || "";
          }
        }
        if (defect.workTypeCode) {
          try {
            const wts: Array<{ code: string; label: string }> = JSON.parse(project.customWorkTypes || "[]");
            const hit = wts.find((w) => w.code === defect.workTypeCode);
            workTypeLabel = hit?.label || "";
          } catch { /* fall through */ }
          if (!workTypeLabel) {
            try {
              const gs = getGlobalSettings();
              const hit = (gs.workTypes || []).find((w) => w.code === defect.workTypeCode);
              workTypeLabel = hit?.label || defect.workTypeCode || "";
            } catch {
              workTypeLabel = defect.workTypeCode || "";
            }
          }
        }
      } else {
        categoryLabel = defect.categoryCode || "";
        workTypeLabel = defect.workTypeCode || "";
      }
    } catch {
      categoryLabel = defect.categoryCode || "";
      workTypeLabel = defect.workTypeCode || "";
    }
    return {
      observation: defect.comment || "",
      actionRequired: defect.actionRequired || "",
      category: categoryLabel,
      workType: workTypeLabel,
    };
  }

  // POST /api/defects/:id/action-summary/regenerate
  // Short-circuits with the cached value when the live hash matches the stored
  // hash. Refuses to overwrite a "manual" summary unless ?force=true.
  app.post("/api/defects/:id/action-summary/regenerate", async (req, res) => {
    try {
      const defectId = Number(req.params.id);
      const defect = await storage.getDefect(defectId);
      if (!defect) return res.status(404).json({ message: "Defect not found" });

      const force = String(req.query.force ?? "").toLowerCase() === "true";
      if (defect.actionSummarySource === "manual" && !force) {
        return res.status(409).json({
          message: "Action summary is manually edited. Pass ?force=true to overwrite.",
          actionSummary: defect.actionSummary,
          actionSummarySource: defect.actionSummarySource,
          actionSummaryInputHash: defect.actionSummaryInputHash,
        });
      }

      const inputs = await buildActionSummaryInputsForDefect(defect);
      const liveHash = buildActionSummaryInput(inputs).hash;

      if (
        !force &&
        defect.actionSummary &&
        defect.actionSummaryInputHash === liveHash
      ) {
        return res.json({
          actionSummary: defect.actionSummary,
          actionSummarySource: defect.actionSummarySource,
          actionSummaryInputHash: defect.actionSummaryInputHash,
          source: defect.actionSummarySource,
          stale: false,
          cached: true,
        });
      }

      const result = await generateActionSummary(inputs);
      const updated = await storage.updateDefect(defectId, {
        actionSummary: result.summary,
        actionSummarySource: result.source,
        actionSummaryInputHash: result.hash,
      } as any);
      if (!updated) return res.status(500).json({ message: "Failed to persist action summary" });

      res.json({
        actionSummary: updated.actionSummary,
        actionSummarySource: updated.actionSummarySource,
        actionSummaryInputHash: updated.actionSummaryInputHash,
        source: result.source,
        fallbackReason: result.fallbackReason,
        stale: false,
        cached: false,
      });
    } catch (err: any) {
      console.error("[action-summary] regenerate failed:", err);
      res.status(500).json({ message: err?.message || "Failed to regenerate action summary" });
    }
  });

  // POST /api/reports/:id/action-summaries/regenerate
  // Bulk regenerate every defect in a report. Sequential to keep rate-limit
  // risk low. Skips "manual" entries unless force=true. Cached-and-fresh
  // defects do NOT trigger an API call.
  app.post("/api/reports/:id/action-summaries/regenerate", async (req, res) => {
    try {
      const reportId = Number(req.params.id);
      const report = await storage.getReport(reportId);
      if (!report) return res.status(404).json({ message: "Report not found" });
      const force = String(req.query.force ?? "").toLowerCase() === "true";

      const defectsInReport = (await storage.getDefectsByReport(reportId)).filter((d) => !isNoteRecord(d)); // WP5

      const results: Array<{
        defectId: number;
        uid: string;
        action: "generated" | "cached" | "skipped-manual" | "error";
        source?: "ai" | "fallback" | "manual";
        fallbackReason?: string;
        error?: string;
      }> = [];
      let counts = { generated: 0, cached: 0, skippedManual: 0, errors: 0, ai: 0, fallback: 0 };

      for (const d of defectsInReport) {
        try {
          if (d.actionSummarySource === "manual" && !force) {
            results.push({ defectId: d.id, uid: d.uid, action: "skipped-manual", source: "manual" });
            counts.skippedManual++;
            continue;
          }
          const inputs = await buildActionSummaryInputsForDefect(d);
          const liveHash = buildActionSummaryInput(inputs).hash;
          if (!force && d.actionSummary && d.actionSummaryInputHash === liveHash) {
            results.push({ defectId: d.id, uid: d.uid, action: "cached", source: d.actionSummarySource as any });
            counts.cached++;
            continue;
          }
          const result = await generateActionSummary(inputs);
          await storage.updateDefect(d.id, {
            actionSummary: result.summary,
            actionSummarySource: result.source,
            actionSummaryInputHash: result.hash,
          } as any);
          results.push({
            defectId: d.id,
            uid: d.uid,
            action: "generated",
            source: result.source,
            fallbackReason: result.fallbackReason,
          });
          counts.generated++;
          if (result.source === "ai") counts.ai++; else counts.fallback++;
        } catch (e: any) {
          console.error(`[action-summary] bulk failure on defect ${d.id}:`, e);
          results.push({ defectId: d.id, uid: d.uid, action: "error", error: e?.message || "unknown" });
          counts.errors++;
        }
      }
      res.json({ reportId, totalDefects: defectsInReport.length, counts, results });
    } catch (err: any) {
      console.error("[action-summary] bulk regenerate failed:", err);
      res.status(500).json({ message: err?.message || "Failed to bulk-regenerate action summaries" });
    }
  });

  // GET /api/reports/:id/action-summaries/stale
  // Powers the per-row Stale badge, the "N stale" count next to the regenerate
  // button, and the export-time confirm dialog.
  app.get("/api/reports/:id/action-summaries/stale", async (req, res) => {
    try {
      const reportId = Number(req.params.id);
      const report = await storage.getReport(reportId);
      if (!report) return res.status(404).json({ message: "Report not found" });

      // Notes have no action, so they never need an action summary (WP5).
      const defectsInReport = (await storage.getDefectsByReport(reportId)).filter((d) => !isNoteRecord(d));
      const stale: Array<{ defectId: number; uid: string; reason: "missing" | "hash-mismatch" }> = [];
      for (const d of defectsInReport) {
        const inputs = await buildActionSummaryInputsForDefect(d);
        if (isActionSummaryStale(
          { actionSummary: d.actionSummary ?? null, actionSummaryInputHash: d.actionSummaryInputHash ?? null },
          inputs,
        )) {
          stale.push({
            defectId: d.id,
            uid: d.uid,
            reason: d.actionSummary ? "hash-mismatch" : "missing",
          });
        }
      }
      res.json({ reportId, total: defectsInReport.length, staleCount: stale.length, stale });
    } catch (err: any) {
      console.error("[action-summary] stale check failed:", err);
      res.status(500).json({ message: err?.message || "Failed to compute stale summaries" });
    }
  });
  // ===================== END §2.2 endpoints =====================

  // === HISTORY ===
  app.get("/api/defects/:id/observation-history", async (req, res) => {
    const entries = await storage.getObservationHistory(Number(req.params.id));
    // Join report info for each entry
    const result = await Promise.all(entries.map(async (entry) => {
      const report = await storage.getReport(entry.reportId);
      return {
        ...entry,
        reportName: report ? `Insp-${report.inspectionNumber || "01"}` : "Unknown",
        reportDate: report?.inspectionDate || report?.createdAt || "",
      };
    }));
    res.json(result);
  });

  app.get("/api/defects/:id/action-history", async (req, res) => {
    const entries = await storage.getActionHistory(Number(req.params.id));
    const result = await Promise.all(entries.map(async (entry) => {
      const report = await storage.getReport(entry.reportId);
      return {
        ...entry,
        reportName: report ? `Insp-${report.inspectionNumber || "01"}` : "Unknown",
        reportDate: report?.inspectionDate || report?.createdAt || "",
      };
    }));
    res.json(result);
  });

  // Unified, merged history log for a defect: observation + action + note + status,
  // newest-first. age = "current" iff entry.reportId === currentReportId (the report
  // context being viewed, passed as ?currentReportId=N; defaults to the defect's own report).
  app.get("/api/defects/:id/history", async (req, res) => {
    const defectId = Number(req.params.id);
    const defect = await storage.getDefect(defectId);
    if (!defect) return res.status(404).json({ message: "Defect not found" });
    const currentReportId = req.query.currentReportId != null
      ? Number(req.query.currentReportId)
      : (defect.reportId ?? null);
    const project = await storage.getProject(defect.projectId);
    const authorReport = currentReportId != null ? await storage.getReport(currentReportId) : undefined;
    const defaultAuthor = (authorReport as any)?.inspector || project?.inspector || "";

    const [obs, act, notes, stat] = await Promise.all([
      storage.getObservationHistory(defectId),
      storage.getActionHistory(defectId),
      storage.getInspectionNotes(defectId),
      storage.getStatusHistory(defectId),
    ]);

    // Resolve report metadata (inspection number) for each distinct reportId once.
    const reportIds = new Set<number>();
    obs.forEach((h) => h.reportId != null && reportIds.add(h.reportId));
    act.forEach((h) => h.reportId != null && reportIds.add(h.reportId));
    notes.forEach((n) => n.reportId != null && reportIds.add(n.reportId));
    stat.forEach((s) => s.reportId != null && reportIds.add(s.reportId));
    const reportMap = new Map<number, any>();
    await Promise.all(Array.from(reportIds).map(async (rid) => {
      const r = await storage.getReport(rid);
      if (r) reportMap.set(rid, r);
    }));
    const inspNum = (rid: number | null | undefined): string => {
      if (rid == null) return "";
      return reportMap.get(rid)?.inspectionNumber || "";
    };

    type Entry = { kind: string; date: string; inspectionNumber: string; author: string; text: string; age: "current" | "prior"; reportId: number | null };
    const entries: Entry[] = [];
    const ageOf = (rid: number | null | undefined): "current" | "prior" =>
      currentReportId != null && rid === currentReportId ? "current" : "prior";

    // Previous wording saved during the record's own inspection is edit bookkeeping
    // (autosave), not history: the current text is in the field. Only wording from
    // earlier inspections is listed.
    const ownReport = defect.reportId ?? null;
    const shown = (rid: number | null | undefined) => ownReport == null || rid !== ownReport;
    for (const h of obs) {
      if (!shown(h.reportId)) continue;
      entries.push({ kind: "observation", date: h.createdAt, inspectionNumber: inspNum(h.reportId), author: defaultAuthor, text: h.text, age: ageOf(h.reportId), reportId: h.reportId ?? null });
    }
    for (const h of act) {
      if (!shown(h.reportId)) continue;
      entries.push({ kind: "action", date: h.createdAt, inspectionNumber: inspNum(h.reportId), author: defaultAuthor, text: h.text, age: ageOf(h.reportId), reportId: h.reportId ?? null });
    }
    for (const n of notes) {
      entries.push({ kind: "note", date: n.createdAt, inspectionNumber: inspNum(n.reportId), author: n.author || defaultAuthor, text: n.text, age: ageOf(n.reportId), reportId: n.reportId ?? null });
    }
    for (const s of stat) {
      const text = `${s.oldStatus || "?"} \u2192 ${s.newStatus}`;
      entries.push({ kind: "status", date: s.createdAt || "", inspectionNumber: inspNum(s.reportId), author: defaultAuthor, text, age: ageOf(s.reportId), reportId: s.reportId ?? null });
    }

    // Newest-first by date (fallback stable on empty dates).
    entries.sort((a, b) => (b.date || "").localeCompare(a.date || ""));
    res.json(entries);
  });

  // Add a note for this inspection — inserts an inspectionNotes row (does NOT overwrite
  // the canonical observation/action text). Flips the "amended this inspection" badge.
  app.post("/api/defects/:id/notes", async (req, res) => {
    const defectId = Number(req.params.id);
    const existing = await storage.getDefect(defectId);
    if (!existing) return res.status(404).json({ message: "Defect not found" });
    const text = req.body.text;
    if (!text || !String(text).trim()) return res.status(400).json({ message: "Text is required" });
    const reportId = req.body.reportId != null ? Number(req.body.reportId) : existing.reportId;
    if (reportId == null) return res.status(400).json({ message: "reportId is required" });
    const project = await storage.getProject(existing.projectId);
    const note = await storage.createInspectionNote({
      defectId,
      reportId,
      author: req.body.author || ((await storage.getReport(reportId)) as any)?.inspector || project?.inspector || "",
      text: String(text).trim(),
      createdAt: new Date().toISOString(),
    });
    res.status(201).json(note);
  });

  // === INSPECTION NOTES (explicit add-note for observation/action) ===
  app.post("/api/defects/:id/observation-note", async (req, res) => {
    const defectId = Number(req.params.id);
    const existing = await storage.getDefect(defectId);
    if (!existing) return res.status(404).json({ message: "Defect not found" });
    const text = req.body.text;
    if (!text || !text.trim()) return res.status(400).json({ message: "Text is required" });
    const now = new Date().toISOString();
    const reportId = req.body.reportId ? Number(req.body.reportId) : existing.reportId;
    // Save old observation as history entry
    if (existing.comment?.trim()) {
      await storage.createObservationHistory({
        defectId,
        reportId: reportId!,
        text: existing.comment,
        createdAt: now,
      });
    }
    // Update defect comment to the new note
    const updated = await storage.updateDefect(defectId, { comment: text });
    res.json(updated);
  });

  app.post("/api/defects/:id/action-note", async (req, res) => {
    const defectId = Number(req.params.id);
    const existing = await storage.getDefect(defectId);
    if (!existing) return res.status(404).json({ message: "Defect not found" });
    const text = req.body.text;
    if (!text || !text.trim()) return res.status(400).json({ message: "Text is required" });
    const now = new Date().toISOString();
    const reportId = req.body.reportId ? Number(req.body.reportId) : existing.reportId;
    // Save old action as history entry
    if (existing.actionRequired?.trim()) {
      await storage.createActionHistory({
        defectId,
        reportId: reportId!,
        text: existing.actionRequired,
        createdAt: now,
      });
    }
    // Update defect actionRequired to the new note
    const updated = await storage.updateDefect(defectId, { actionRequired: text });
    res.json(updated);
  });

  app.delete("/api/defects/:id", async (req, res) => {
    await storage.deleteDefect(Number(req.params.id));
    res.status(204).end();
  });

  // === PHOTOS ===
  app.get("/api/defects/:defectId/photos", async (req, res) => {
    const photos = await storage.getPhotosByDefect(Number(req.params.defectId));
    res.json(photos);
  });

  // Upload photo with slot ('complete' or 'wip<N>' for any positive integer N)
  app.post("/api/defects/:defectId/photos", upload.single("photo"), async (req, res) => {
    if (!req.file) return res.status(400).json({ message: "No file uploaded" });
    const slot = req.body.slot || "wip1";
    if (!(slot === "complete" || /^wip[1-9][0-9]*$/.test(slot))) {
      return res.status(400).json({ message: "Invalid slot. Must be 'complete' or 'wip<N>' where N is a positive integer." });
    }

    const defectId = Number(req.params.defectId);

    // If a photo already exists in this slot, replace it
    const existingPhotos = await storage.getPhotosByDefect(defectId);
    const existingInSlot = existingPhotos.find((p) => p.slot === slot);
    if (existingInSlot) {
      // Delete old photo file and record
      const oldPath = path.join(uploadDir, existingInSlot.filename);
      if (fs.existsSync(oldPath)) fs.unlinkSync(oldPath);
      await storage.deletePhoto(existingInSlot.id);
    }

    const reportId = req.body.reportId ? Number(req.body.reportId) : null;
    const photo = await storage.createPhoto({
      defectId,
      reportId,
      originReportId: reportId, // new upload → origin is this report
      filename: req.file.filename,
      caption: req.body.caption || null,
      slot,
      createdAt: new Date().toISOString(),
    });
    // Compress/resize the stored original so we don't keep full phone-resolution
    // files on disk. Write to a temp file and atomically rename over the original
    // so a sharp failure can never lose the upload — if anything goes wrong, the
    // raw multer-saved original is left in place.
    const origPath = path.join(uploadDir, req.file.filename);
    try {
      const tmpPath = `${origPath}.resized.tmp`;
      await sharp(origPath)
        .resize(2000, 2000, { fit: "inside", withoutEnlargement: true })
        .jpeg({ quality: 82 })
        .toFile(tmpPath);
      fs.renameSync(tmpPath, origPath);
    } catch (err) {
      console.warn("Original photo resize failed; keeping raw upload:", err);
      // Best-effort cleanup of a partial temp file if it exists.
      try {
        const tmpPath = `${origPath}.resized.tmp`;
        if (fs.existsSync(tmpPath)) fs.unlinkSync(tmpPath);
      } catch {
        /* ignore */
      }
    }

    // Generate compressed thumbnail for report exports
    try {
      const thumbPath = path.join(thumbDir, req.file.filename);
      await sharp(origPath)
        .resize(800, 600, { fit: "inside", withoutEnlargement: true })
        .jpeg({ quality: 70 })
        .toFile(thumbPath);
    } catch (err) {
      console.warn("Thumbnail generation failed:", err);
    }

    res.status(201).json(photo);
  });

  // === Checklist photos (per item, per location) ===
  app.post("/api/checklists/:id/photos", upload.single("photo"), async (req, res) => {
    if (!req.file) return res.status(400).json({ message: "No file uploaded" });
    const id = Number(req.params.id);
    const cl: any = sqlite.prepare(`SELECT id FROM inspection_checklists WHERE id = ?`).get(id);
    const entryKey = String(req.body.entryKey || "");
    if (!cl || !/^[A-Za-z]+@[A-Z0-9.]*$/.test(entryKey)) {
      removeChecklistFiles([req.file.filename]);
      return res.status(400).json({ message: "Unknown checklist item" });
    }
    await processUploadedPhoto(req.file.filename);
    const info = sqlite.prepare(`INSERT INTO checklist_photos (checklist_id, entry_key, filename, caption, created_at) VALUES (?, ?, ?, ?, ?)`)
      .run(id, entryKey, req.file.filename, String(req.body.caption || "").slice(0, 500), new Date().toISOString());
    const photo = listChecklistPhotos(id).find((p) => p.id === Number(info.lastInsertRowid));
    res.status(201).json(photo);
  });

  app.patch("/api/checklist-photos/:id", (req, res) => {
    const id = Number(req.params.id);
    sqlite.prepare(`UPDATE checklist_photos SET caption = ? WHERE id = ?`).run(String(req.body?.caption ?? "").slice(0, 500), id);
    res.json({ ok: true });
  });

  app.delete("/api/checklist-photos/:id", (req, res) => {
    const id = Number(req.params.id);
    const row: any = sqlite.prepare(`SELECT filename FROM checklist_photos WHERE id = ?`).get(id);
    sqlite.prepare(`DELETE FROM checklist_photos WHERE id = ?`).run(id);
    if (row) removeChecklistFiles([row.filename]);
    res.status(204).end();
  });

  // Serve compressed thumbnails for report exports
  app.use("/api/thumbs", (req, res, next) => {
    const filePath = path.join(thumbDir, path.basename(req.path));
    if (fs.existsSync(filePath)) {
      res.sendFile(filePath);
    } else {
      const origPath = path.join(uploadDir, path.basename(req.path));
      if (fs.existsSync(origPath)) res.sendFile(origPath);
      else res.status(404).json({ message: "File not found" });
    }
  });

  // Download photos for a report as a zip.
  // scope=current (default): only photos with report_id matching this report.
  // scope=all: every photo across the entire project.
  app.get("/api/reports/:reportId/photos-zip", async (req, res) => {
    try {
      const reportId = Number(req.params.reportId);
      const report = await storage.getReport(reportId);
      if (!report) return res.status(404).json({ message: "Report not found" });
      const scope = (req.query.scope as string) || "current";

      // Sanitise names for filename
      const project = await storage.getProject(report.projectId);
      const safeName = (s: string) => s.replace(/[^a-zA-Z0-9_-]/g, "_").slice(0, 40);
      const projectSlug = project ? safeName(project.name) : `project-${report.projectId}`;
      const reportSlug = report.inspectionNumber ? `Insp-${safeName(report.inspectionNumber)}` : `report-${reportId}`;

      // Collect defects: current report only for scope=current, entire project for scope=all
      const defectList = scope === "all"
        ? await storage.getDefectsByProject(report.projectId)
        : await storage.getDefectsByReport(reportId);

      const archive = archiver("zip", { zlib: { level: 1 } });
      let included = 0;
      const seen = new Set<string>(); // prevent duplicate filenames in zip

      for (const defect of defectList) {
        const defectPhotos = await storage.getPhotosByDefect(defect.id);
        for (const photo of defectPhotos) {
          // For scope=current, only include photos tagged to this report
          if (scope !== "all" && photo.reportId !== reportId) continue;
          const filePath = path.join(uploadDir, photo.filename);
          if (!fs.existsSync(filePath)) continue;
          let zipName = `${defect.uid}_${photo.slot}.jpg`;
          if (seen.has(zipName)) zipName = `${defect.uid}_${photo.slot}_${photo.id}.jpg`;
          seen.add(zipName);
          archive.file(filePath, { name: zipName });
          included++;
        }
      }

      // No silent fallback — if no photos match, return a clear error
      if (included === 0) {
        return res.status(404).json({
          message: scope === "all"
            ? "No photos found in this project"
            : "No photos uploaded during this inspection",
        });
      }

      const filenameSuffix = scope === "all" ? "all" : reportSlug;
      res.setHeader("Content-Type", "application/zip");
      res.setHeader(
        "Content-Disposition",
        `attachment; filename="photos-${projectSlug}-${filenameSuffix}.zip"`,
      );
      archive.pipe(res);
      await archive.finalize();
    } catch (err: any) {
      console.error("Zip error:", err);
      if (!res.headersSent) res.status(500).json({ message: "Failed to create zip" });
    }
  });

  // Update photo fields (caption, newOverride, reportId)
  app.patch("/api/photos/:id", async (req, res) => {
    const id = Number(req.params.id);
    const existing = await storage.getPhoto(id);
    if (!existing) return res.status(404).json({ message: "Photo not found" });
    if (req.body.caption !== undefined) {
      await storage.updatePhotoCaption(id, req.body.caption || "");
    }
    if (req.body.newOverride !== undefined) {
      await storage.updatePhotoNewOverride(id, req.body.newOverride);
    }
    if (req.body.reportId !== undefined) {
      await storage.updatePhotoReportId(id, req.body.reportId);
    }
    const photo = await storage.getPhoto(id);
    res.json(photo);
  });

  app.delete("/api/photos/:id", async (req, res) => {
    const photo = await storage.deletePhoto(Number(req.params.id));
    if (photo) {
      const filePath = path.join(uploadDir, photo.filename);
      if (fs.existsSync(filePath)) fs.unlinkSync(filePath);
    }
    res.status(204).end();
  });

  // === NEXT UID ===
  app.get("/api/projects/:projectId/next-uid", async (req, res) => {
    const prefix = req.query.prefix as string | undefined;
    const uid = await storage.getNextDefectUid(Number(req.params.projectId), prefix);
    res.json({ uid });
  });

  // === PDF REPORT DATA (scoped to report) ===
  app.get("/api/reports/:id/report-data", async (req, res) => {
    const report = await storage.getReport(Number(req.params.id));
    if (!report) return res.status(404).json({ message: "Report not found" });
    const project = await storage.getProject(report.projectId);
    if (!project) return res.status(404).json({ message: "Project not found" });

    // Determine the inspection window: [report.createdAt, nextReport.createdAt)
    const allReports = await storage.getReportsByProject(report.projectId);
    const sortedReports = allReports.sort((a, b) => a.createdAt.localeCompare(b.createdAt));
    const reportIdx = sortedReports.findIndex(r => r.id === report.id);
    const windowStart = report.createdAt;
    const windowEnd = reportIdx >= 0 && reportIdx + 1 < sortedReports.length
      ? sortedReports[reportIdx + 1].createdAt
      : new Date("2099-12-31T23:59:59Z").toISOString();

    const reportDefects = await storage.getDefectsByReport(report.id);
    const projectRowsForLineage = await storage.getDefectsByProject(project.id);
    const defectsWithPhotos = await Promise.all(
      reportDefects.map(async (d) => {
        const defectPhotos = await storage.getPhotosByDefect(d.id);
        const locations = await storage.getDefectLocations(d.id);
        const obsHistory = await storage.getObservationHistory(d.id);
        const actHistory = await storage.getActionHistory(d.id);
        const statHistory = await storage.getStatusHistory(d.id);

        // Compute DefectEvents
        const isNew = !!(d.createdAt && d.createdAt >= windowStart && d.createdAt < windowEnd);
        const obsAmended = obsHistory.some(h => h.createdAt >= windowStart && h.createdAt < windowEnd);
        const actAmended = actHistory.some(h => h.createdAt >= windowStart && h.createdAt < windowEnd);
        const photosAdded = defectPhotos.filter(p =>
          p.newOverride === "new" ? true
          : p.newOverride === "not-new" ? false
          : (p.originReportId ?? p.reportId) === report.id
        );
        const locsAdded = locations.filter(l => l.createdAt && l.createdAt >= windowStart && l.createdAt < windowEnd);
        const locsAmended = locations.filter(l => (l as any).updatedAt && (l as any).updatedAt >= windowStart && (l as any).updatedAt < windowEnd);
        const statusChanges = statHistory.filter(s => s.createdAt && s.createdAt >= windowStart && s.createdAt < windowEnd);
        const lastStatusChange = statusChanges.length > 0 ? statusChanges[0] : undefined;

        const events = {
          isNew,
          amendedFields: {
            observation: obsAmended,
            action: actAmended,
            photos: isNew ? defectPhotos.length : photosAdded.length,
            locationsAdded: locsAdded.length,
            locationsAmended: locsAmended.length,
            statusChange: lastStatusChange ? { from: lastStatusChange.oldStatus || "", to: lastStatusChange.newStatus } : undefined,
          },
          photosAddedThisInspection: photosAdded.map(p => p.id),
        };

        // Build the rendered photo set.
        //   Open items (covers display-Open + display-Amended): use the cumulative
        //   timeline across the whole clone lineage so we never lose photo history if a
        //   prior clone dropped a file. Deduped + date-sorted by getAllPhotosForItem.
        //   Non-Open items (Complete/Closed/Archived): unchanged — only this row's photos.
        const basePhotos = d.status === "open"
          ? await storage.getAllPhotosForItem(d.projectId, d.uid)
          : defectPhotos;

        // Mark each photo with isThisInspection flag (respects manual override)
        // Uses originReportId (first inspection photo appeared in) instead of reportId.
        // wipNumber is the 1-based position in the date-sorted timeline; renderers
        // consume it for the "WIP {n}" caption instead of the stored slot.
        const photosWithFlag = basePhotos.map((p, idx) => ({
          ...p,
          wipNumber: idx + 1,
          isThisInspection: p.newOverride === "new" ? true
            : p.newOverride === "not-new" ? false
            : (p.originReportId ?? p.reportId) === report.id,
        }));

        // WP8: was this record carried in from an earlier inspection? Clones are stamped
        // with the clone time, so events.isNew cannot tell; an earlier row in the same
        // lineage (same UID or a former UID) can.
        const lineageUids = new Set<string>([d.uid, ...storage.resolveUidAliases(d.projectId, d.uid)]);
        const carriedIn = projectRowsForLineage.some((x) => x.id !== d.id && x.reportId != null && x.reportId < report.id && lineageUids.has(x.uid));

        return { ...d, photos: photosWithFlag, locations, observationHistory: obsHistory, actionHistory: actHistory, statusHistory: statHistory, events: { ...events, carriedIn } };
      })
    );
    // Include all project defects for the cumulative summary section
    const allProjectDefects = await storage.getDefectsByProject(project.id);
    // Project Status blocks (per-project; render on every report). Pass 1: returned in full,
    // no audience filtering — the tree-builder will filter in Pass 2.
    const narrativeHolds = await storage.getNarrativeHolds(project.id);
    const programSchedule = await storage.getProgramSchedule(project.id);
    const stageProgressMap = await storage.getStageProgressMap(project.id);
    res.json({
      project, report, defects: defectsWithPhotos, allProjectDefects,
      projectStatus: { narrativeHolds, programSchedule: programSchedule ?? null, stageProgressMap: stageProgressMap ?? null, bracketActions: (project as any).bracketActions ? listBracketActions(project.id) : [], bracketWindow: { start: windowStart, end: windowEnd },
        // 2.2 Bracket Record Review: the reviews recorded for this inspection, plus earlier
        // rectification reviews still awaiting closure (already scoped; see helper).
        bracketReviews: (project as any).bracketActions ? bracketReviewsForInspection(project.id, report.id, sortedReports) : [],
        reviewsScoped: true },
      // Inspection checklist for this inspection (null when none was started).
      checklist: getChecklistForReport(report.id),
      // WP6: Project Instructions as they stood for this report (new projects only).
      projectInstructions: (project.featureVersion ?? 1) >= 2
        ? instructionsForReport(project.id, windowEnd).map((i) => ({ ...i, workTypeLabels: i.workTypes.map((c) => labelForWorkType(project, c)) }))
        : [],
    });
  });

  // Legacy: project-level report-data (returns all defects across all reports)
  app.get("/api/projects/:id/report-data", async (req, res) => {
    const project = await storage.getProject(Number(req.params.id));
    if (!project) return res.status(404).json({ message: "Project not found" });
    const projectDefects = await storage.getDefectsByProject(project.id);
    const defectsWithPhotos = await Promise.all(
      projectDefects.map(async (d) => {
        const defectPhotos = await storage.getPhotosByDefect(d.id);
        const locations = await storage.getDefectLocations(d.id);
        return { ...d, photos: defectPhotos, locations };
      })
    );
    res.json({ project, defects: defectsWithPhotos });
  });

  // === ELEVATIONS ===
  app.get("/api/projects/:projectId/elevations", async (req, res) => {
    const elev = await storage.getElevationsByProject(Number(req.params.projectId));
    res.json(elev);
  });

  app.get("/api/elevations/:id", async (req, res) => {
    const elev = await storage.getElevation(Number(req.params.id));
    if (!elev) return res.status(404).json({ message: "Elevation not found" });
    res.json(elev);
  });

  app.post("/api/projects/:projectId/elevations", elevationUpload.single("file"), async (req, res) => {
    if (!req.file) return res.status(400).json({ message: "No file uploaded" });
    const projectId = Number(req.params.projectId);
    const name = req.body.name || req.file.originalname;
    const fileType = req.file.mimetype === "application/pdf" ? "pdf" : "image";
    const elev = await storage.createElevation({
      projectId,
      name,
      filename: req.file.filename,
      fileType,
      createdAt: new Date().toISOString(),
    });
    res.status(201).json(elev);
  });

  app.delete("/api/elevations/:id", async (req, res) => {
    const elev = await storage.getElevation(Number(req.params.id));
    if (elev) {
      const filePath = path.join(uploadDir, elev.filename);
      if (fs.existsSync(filePath)) fs.unlinkSync(filePath);
    }
    await storage.deleteElevation(Number(req.params.id));
    res.status(204).end();
  });

  // === MARKERS ===
  type DefectRow = {
    id: number; uid: string; status: string; report_id: number;
    record_type: string | null; category_code: string | null; action_needed: number | null;
    comment: string | null;
  };

  app.get("/api/elevations/:elevationId/markers", async (req, res) => {
    const markerList = await storage.getMarkersByElevation(Number(req.params.elevationId));
    res.json(markerList);
  });

  // Resolve every pin on an elevation against a specific inspection.
  // The canvas needs to know, for each pin, which record it represents *in the report the
  // user is looking at* — not merely the row id the pin was created against, because Start
  // Next Inspection clones each record into a fresh row and the Stage 2 migration renamed
  // UIDs in place. Resolution therefore walks the lineage: row id, then UID, then any
  // legacy_id rename chain. Pins whose record is absent from this report are returned with
  // inReport:false and their last known state so the drawing can show them without
  // pretending they are live.
  app.get("/api/elevations/:elevationId/markers/resolved", async (req, res) => {
    try {
      const elevationId = Number(req.params.elevationId);
      const elevation = await storage.getElevation(elevationId);
      if (!elevation) return res.status(404).json({ message: "Elevation not found" });
      const projectId = elevation.projectId;

      const reportId = req.query.reportId != null ? Number(req.query.reportId) : null;
      if (reportId != null && Number.isNaN(reportId)) {
        return res.status(400).json({ message: "reportId must be a number" });
      }

      const markerList = await storage.getMarkersByElevation(elevationId);

      // A pin can only show one state, and that state may belong to an earlier inspection
      // than the one being viewed. Naming that inspection is what stops a green pin from
      // looking like it contradicts an open form.
      const inspectionNumbers = new Map<number, string>();
      for (const r of sqlite.prepare(
        `SELECT id, inspection_number FROM reports WHERE project_id = ?`,
      ).all(projectId) as Array<{ id: number; inspection_number: string }>) {
        inspectionNumbers.set(r.id, String(r.inspection_number));
      }

      const project = await storage.getProject(projectId);
      const categoryNames = new Map<string, string>();
      const rawCategories = (project as any)?.categories;
      if (rawCategories) {
        try {
          const parsed = typeof rawCategories === "string" ? JSON.parse(rawCategories) : rawCategories;
          if (Array.isArray(parsed)) {
            for (const c of parsed) {
              if (c && c.code) categoryNames.set(String(c.code), String(c.label ?? c.name ?? c.code));
            }
          }
        } catch {
          // A malformed categories blob must not take the drawing down; codes still render.
        }
      }

      const aliasCache = new Map<string, string[]>();
      const aliasesFor = (uid: string): string[] => {
        let v = aliasCache.get(uid);
        if (!v) {
          v = storage.resolveUidAliases(projectId, uid);
          aliasCache.set(uid, v);
        }
        return v;
      };

      const findInReport = (uids: string[], targetReport: number) => {
        const placeholders = uids.map(() => "?").join(", ");
        return sqlite.prepare(`
          SELECT id, uid, status, report_id, record_type, category_code, action_needed, comment
          FROM defects
          WHERE project_id = ? AND report_id = ? AND uid IN (${placeholders})
          ORDER BY id DESC
          LIMIT 1
        `).get(projectId, targetReport, ...uids) as DefectRow | undefined;
      };

      const findLatest = (uids: string[]) => {
        const placeholders = uids.map(() => "?").join(", ");
        return sqlite.prepare(`
          SELECT id, uid, status, report_id, record_type, category_code, action_needed, comment
          FROM defects
          WHERE project_id = ? AND uid IN (${placeholders})
          ORDER BY report_id DESC, id DESC
          LIMIT 1
        `).get(projectId, ...uids) as DefectRow | undefined;
      };

      const lastPhotoFor = (defectId: number) =>
        sqlite.prepare(`
          SELECT filename, caption, slot
          FROM photos
          WHERE defect_id = ?
          ORDER BY id DESC
          LIMIT 1
        `).get(defectId) as { filename: string; caption: string | null; slot: string } | undefined;

      const out = markerList.map((marker) => {
        const uids = Array.from(new Set(aliasesFor(marker.defectUid).concat(marker.defectUid)));

        let row: DefectRow | undefined;
        let via: string | null = null;

        if (reportId != null) {
          row = findInReport(uids, reportId);
          if (row) via = row.uid === marker.defectUid ? "uid" : "rename";
        }
        if (!row) {
          row = findLatest(uids);
          if (row) via = row.uid === marker.defectUid ? "uid-latest" : "rename-latest";
        }
        // Fall back to the stored row id only if lineage found nothing at all, so a pin
        // pointing at a superseded row still resolves to something rather than an orphan.
        if (!row && marker.defectId) {
          row = sqlite.prepare(`
            SELECT id, uid, status, report_id, record_type, category_code, action_needed, comment
            FROM defects WHERE id = ?
          `).get(marker.defectId) as DefectRow | undefined;
          if (row) via = "id";
        }

        if (!row) return { ...marker, resolved: null };

        const photo = lastPhotoFor(row.id);
        return {
          ...marker,
          resolved: {
            defectId: row.id,
            uid: row.uid,
            status: row.status,
            recordType: row.record_type ?? "defect",
            // WP5: notes show as neutral grey pins.
            isNote: row.record_type === "observation" && row.action_needed === 0,
            categoryCode: row.category_code ?? null,
            categoryName: row.category_code ? categoryNames.get(row.category_code) ?? row.category_code : null,
            reportId: row.report_id,
            inspectionNumber: inspectionNumbers.get(row.report_id) ?? null,
            inReport: reportId != null ? row.report_id === reportId : true,
            resolvedVia: via,
            // The record's current observation wording, so the pin pop-up never shows the
            // copy taken when the pin was placed.
            comment: row.comment ?? "",
            lastPhoto: photo ? { filename: photo.filename, caption: photo.caption, slot: photo.slot } : null,
          },
        };
      });

      res.json(out);
    } catch (err) {
      console.error("[markers/resolved] failed:", err);
      res.status(500).json({ message: "Failed to resolve markers" });
    }
  });

  app.post("/api/elevations/:elevationId/markers", async (req, res) => {
    const elevationId = Number(req.params.elevationId);
    const data = {
      ...req.body,
      elevationId,
      createdAt: new Date().toISOString(),
    };
    const parsed = insertMarkerSchema.safeParse(data);
    if (!parsed.success) return res.status(400).json({ message: parsed.error.message });
    const marker = await storage.createMarker(parsed.data);
    res.status(201).json(marker);
  });

  app.patch("/api/markers/:id", async (req, res) => {
    const marker = await storage.updateMarker(Number(req.params.id), req.body);
    if (!marker) return res.status(404).json({ message: "Marker not found" });
    res.json(marker);
  });

  app.delete("/api/markers/:id", async (req, res) => {
    await storage.deleteMarker(Number(req.params.id));
    res.status(204).end();
  });

  // === DEFECT LOCATIONS ===
  app.get("/api/defects/:defectId/locations", async (req, res) => {
    const locations = await storage.getDefectLocations(Number(req.params.defectId));
    res.json(locations);
  });

  app.post("/api/defects/:defectId/locations", async (req, res) => {
    try {
      const defectId = Number(req.params.defectId);
      const defect = await storage.getDefect(defectId);
      if (!defect) return res.status(404).json({ message: "Defect not found" });

      const existing = await storage.getDefectLocations(defectId);
      const displayOrder = req.body.displayOrder ?? existing.length;

      const data = {
        ...req.body,
        defectId,
        displayOrder,
        createdAt: new Date().toISOString(),
      };
      const parsed = insertDefectLocationSchema.safeParse(data);
      if (!parsed.success) return res.status(400).json({ message: parsed.error.message });
      const location = await storage.createDefectLocation(parsed.data);
      res.status(201).json(location);
    } catch (err: any) {
      res.status(500).json({ message: err.message || "Failed to create location" });
    }
  });

  app.patch("/api/defect-locations/:id", async (req, res) => {
    const location = await storage.updateDefectLocation(Number(req.params.id), req.body);
    if (!location) return res.status(404).json({ message: "Location not found" });
    res.json(location);
  });

  app.delete("/api/defect-locations/:id", async (req, res) => {
    await storage.deleteDefectLocation(Number(req.params.id));
    res.status(204).end();
  });

  // ==================== ADMIN: PHOTO AUDIT & CORRECTIVE BACKFILL ====================

  // Audit: show photo→report_id distribution for a project
  app.get("/api/admin/photo-report-audit", async (req, res) => {
    const projectId = Number(req.query.projectId);
    if (!projectId) return res.status(400).json({ message: "projectId query param required" });

    const total = sqlite.prepare(
      `SELECT COUNT(*) as cnt FROM photos p JOIN defects d ON d.id = p.defect_id WHERE d.project_id = ?`
    ).get(projectId) as { cnt: number };

    const byReportId = sqlite.prepare(
      `SELECT p.report_id, r.inspection_number, r.inspection_date, COUNT(*) as cnt
       FROM photos p
       JOIN defects d ON d.id = p.defect_id
       LEFT JOIN reports r ON r.id = p.report_id
       WHERE d.project_id = ?
       GROUP BY p.report_id
       ORDER BY p.report_id`
    ).all(projectId) as { report_id: number | null; inspection_number: string; inspection_date: string; cnt: number }[];

    const nullCount = sqlite.prepare(
      `SELECT COUNT(*) as cnt FROM photos p JOIN defects d ON d.id = p.defect_id WHERE d.project_id = ? AND p.report_id IS NULL`
    ).get(projectId) as { cnt: number };

    const byOriginReportId = sqlite.prepare(
      `SELECT p.origin_report_id, r.inspection_number, r.inspection_date, COUNT(*) as cnt
       FROM photos p
       JOIN defects d ON d.id = p.defect_id
       LEFT JOIN reports r ON r.id = p.origin_report_id
       WHERE d.project_id = ?
       GROUP BY p.origin_report_id
       ORDER BY p.origin_report_id`
    ).all(projectId) as { origin_report_id: number | null; inspection_number: string; inspection_date: string; cnt: number }[];

    const carryOverCount = sqlite.prepare(
      `SELECT COUNT(*) as cnt FROM photos p JOIN defects d ON d.id = p.defect_id
       WHERE d.project_id = ? AND p.origin_report_id IS NOT NULL AND p.origin_report_id != p.report_id`
    ).get(projectId) as { cnt: number };

    const sample = sqlite.prepare(
      `SELECT p.id, p.defect_id, p.report_id, p.origin_report_id, p.created_at, p.slot, p.new_override, d.uid as defect_uid
       FROM photos p JOIN defects d ON d.id = p.defect_id
       WHERE d.project_id = ?
       ORDER BY p.report_id, p.id
       LIMIT 50`
    ).all(projectId);

    const carryOverSample = sqlite.prepare(
      `SELECT p.id, p.defect_id, p.report_id, p.origin_report_id, p.slot, d.uid as defect_uid
       FROM photos p JOIN defects d ON d.id = p.defect_id
       WHERE d.project_id = ? AND p.origin_report_id IS NOT NULL AND p.origin_report_id != p.report_id
       ORDER BY p.origin_report_id, p.id
       LIMIT 30`
    ).all(projectId);

    const reports = sqlite.prepare(
      `SELECT id, inspection_number, inspection_date, created_at FROM reports WHERE project_id = ? ORDER BY created_at ASC`
    ).all(projectId);

    res.json({
      projectId, total: total.cnt, nullReportIdCount: nullCount.cnt,
      byReportId, byOriginReportId,
      carryOverCount: carryOverCount.cnt,
      reports, sample, carryOverSample,
    });
  });

  // Corrective backfill: re-assign photo report_ids using timestamp windows.
  // Only touches photos for the specified project. Does NOT overwrite manual overrides.
  app.post("/api/admin/photo-backfill-correct", async (req, res) => {
    const projectId = Number(req.body.projectId);
    if (!projectId) return res.status(400).json({ message: "projectId required in body" });

    const allPhotos = sqlite.prepare(
      `SELECT p.id, p.defect_id, p.created_at, p.new_override, d.project_id
       FROM photos p JOIN defects d ON d.id = p.defect_id
       WHERE d.project_id = ?`
    ).all(projectId) as { id: number; defect_id: number; created_at: string; new_override: string | null; project_id: number }[];

    const projectReports = sqlite.prepare(
      `SELECT id, created_at FROM reports WHERE project_id = ? ORDER BY created_at ASC`
    ).all(projectId) as { id: number; created_at: string }[];

    if (projectReports.length === 0) return res.json({ updated: 0, message: "No reports found for project" });

    const updateStmt = sqlite.prepare(`UPDATE photos SET report_id = ? WHERE id = ?`);
    let updated = 0;

    for (const photo of allPhotos) {
      const photoTs = new Date(photo.created_at).getTime();
      let matched: number | null = null;
      for (let i = 0; i < projectReports.length; i++) {
        const rStart = new Date(projectReports[i].created_at).getTime();
        const rEnd = i + 1 < projectReports.length ? new Date(projectReports[i + 1].created_at).getTime() : Infinity;
        if (photoTs >= rStart && photoTs < rEnd) {
          matched = projectReports[i].id;
          break;
        }
      }
      // If photo predates all reports, assign to first report
      if (matched === null) matched = projectReports[0].id;
      updateStmt.run(matched, photo.id);
      updated++;
    }

    // Record that corrective backfill ran
    sqlite.prepare(`INSERT OR REPLACE INTO meta (key, value) VALUES ('photo_backfill_corrective_p' || ?, ?)`).run(String(projectId), new Date().toISOString());

    res.json({ updated, totalPhotos: allPhotos.length, reportsUsed: projectReports.length });
  });

  // Origin-report backfill: (re-)compute origin_report_id for all photos in a project
  // using UID+slot matching. Can be triggered manually for any project.
  app.post("/api/admin/photo-origin-backfill", async (req, res) => {
    const projectId = req.body.projectId ? Number(req.body.projectId) : null;

    const whereClause = projectId ? `WHERE d.project_id = ?` : ``;
    const params = projectId ? [projectId] : [];

    const allPhotos = sqlite.prepare(`
      SELECT p.id, p.defect_id, p.report_id, p.slot, d.uid as defect_uid, d.project_id,
             r.inspection_number
      FROM photos p
      JOIN defects d ON d.id = p.defect_id
      LEFT JOIN reports r ON r.id = p.report_id
      ${whereClause}
      ORDER BY CAST(r.inspection_number AS INTEGER) ASC, p.id ASC
    `).all(...params) as {
      id: number; defect_id: number; report_id: number | null; slot: string;
      defect_uid: string; project_id: number; inspection_number: string | null;
    }[];

    const originMap = new Map<string, number>();
    const updateStmt = sqlite.prepare(`UPDATE photos SET origin_report_id = ? WHERE id = ?`);
    let updated = 0;
    let carryOvers = 0;

    for (const photo of allPhotos) {
      const key = `${photo.project_id}:${photo.defect_uid}:${photo.slot}`;
      const existingOrigin = originMap.get(key);
      if (existingOrigin !== undefined) {
        updateStmt.run(existingOrigin, photo.id);
        if (existingOrigin !== photo.report_id) carryOvers++;
      } else {
        const origin = photo.report_id;
        if (origin !== null) originMap.set(key, origin);
        updateStmt.run(origin, photo.id);
      }
      updated++;
    }

    res.json({
      updated,
      carryOvers,
      newPhotos: updated - carryOvers,
      projectId: projectId || "all",
    });
  });

  // Strip bad custom work types (LEV/LEVEL, single letters, built-in collisions) across all projects.
  // Idempotent — safe to run repeatedly.
  app.post("/api/admin/cleanup-custom-work-types", async (_req, res) => {
    const result = cleanupCustomWorkTypes();
    res.json({ ok: true, ...result });
  });

  // Recovers categoryCode / audience lost by clones created before the
  // startNextInspection carry-forward fix. For every defect row whose
  // category_code is NULL, walks its clone lineage (same project_id + uid) and
  // inherits the category from the most recent EARLIER row that has one.
  // Audience is inherited the same way, but only when the target row still holds
  // the column default ('both') so deliberate contractor/client tags are never
  // overwritten. Nothing is invented: a lineage with no categorised ancestor is
  // left untouched. dryRun defaults to true (fail-safe); pass {"dryRun": false}
  // to apply. Optional {"projectId": N} narrows the scope to one project.
  app.post("/api/admin/category-lineage-backfill", async (req, res) => {
    try {
      const dryRun = req.body?.dryRun !== false;
      const projectId = req.body?.projectId != null ? Number(req.body.projectId) : null;

      // Candidate rows: missing a category. Ordered so output is stable/reviewable.
      const candidates = sqlite.prepare(
        `SELECT id, project_id, report_id, uid, audience
           FROM defects
          WHERE (category_code IS NULL OR TRIM(category_code) = '')
            ${projectId != null ? "AND project_id = ?" : ""}
          ORDER BY project_id, uid, report_id`
      ).all(...(projectId != null ? [projectId] : [])) as {
        id: number; project_id: number; report_id: number | null;
        uid: string; audience: string | null;
      }[];

      // Nearest categorised ancestor in the same lineage. report_id ordering is the
      // clone order (Start Next Inspection always inserts a higher report_id), so
      // "most recent earlier row" == highest report_id below this one.
      const findAncestor = sqlite.prepare(
        `SELECT category_code, audience, report_id
           FROM defects
          WHERE project_id = ? AND uid = ?
            AND category_code IS NOT NULL AND TRIM(category_code) <> ''
            AND report_id IS NOT NULL AND report_id < ?
          ORDER BY report_id DESC
          LIMIT 1`
      );

      const planned: {
        id: number; projectId: number; reportId: number | null; uid: string;
        categoryCode: string; fromReportId: number; audienceChange?: string;
      }[] = [];
      const noAncestor: { id: number; projectId: number; uid: string }[] = [];

      for (const c of candidates) {
        if (c.report_id == null) { noAncestor.push({ id: c.id, projectId: c.project_id, uid: c.uid }); continue; }
        const anc = findAncestor.get(c.project_id, c.uid, c.report_id) as
          { category_code: string; audience: string | null; report_id: number } | undefined;
        if (!anc) { noAncestor.push({ id: c.id, projectId: c.project_id, uid: c.uid }); continue; }

        // Only restore audience when the row is still at the default. A row that was
        // deliberately tagged contractor/client keeps its own value.
        const restoreAudience =
          anc.audience && anc.audience !== "both" && (c.audience == null || c.audience === "both")
            ? anc.audience
            : undefined;

        planned.push({
          id: c.id, projectId: c.project_id, reportId: c.report_id, uid: c.uid,
          categoryCode: anc.category_code, fromReportId: anc.report_id,
          ...(restoreAudience ? { audienceChange: restoreAudience } : {}),
        });
      }

      const byCategory: Record<string, number> = {};
      for (const p of planned) byCategory[p.categoryCode] = (byCategory[p.categoryCode] || 0) + 1;

      console.log(
        `[category-lineage-backfill] dryRun=${dryRun}, projectId=${projectId ?? "ALL"}, ` +
        `candidates=${candidates.length}, planned=${planned.length}, noAncestor=${noAncestor.length}`
      );

      if (dryRun) {
        return res.json({
          dryRun: true,
          projectId: projectId ?? "ALL",
          candidatesFound: candidates.length,
          plannedUpdates: planned.length,
          byCategory,
          noAncestorCount: noAncestor.length,
          sample: planned.slice(0, 25),
        });
      }

      // Live run — single transaction. Each row is re-checked inside the transaction
      // so a concurrent edit that set a category is never overwritten.
      const recheck = sqlite.prepare(
        `SELECT category_code FROM defects WHERE id = ?`
      );
      const applyCategory = sqlite.prepare(
        `UPDATE defects SET category_code = ? WHERE id = ?`
      );
      const applyAudience = sqlite.prepare(
        `UPDATE defects SET audience = ? WHERE id = ?`
      );

      let updated = 0;
      let audienceUpdated = 0;
      const skipped: number[] = [];

      const run = sqlite.transaction(() => {
        for (const p of planned) {
          const live = recheck.get(p.id) as { category_code: string | null } | undefined;
          if (!live) { skipped.push(p.id); continue; }
          if (live.category_code && live.category_code.trim()) {
            // Someone categorised it since the plan was built — leave it alone.
            skipped.push(p.id);
            continue;
          }
          applyCategory.run(p.categoryCode, p.id);
          updated++;
          if (p.audienceChange) {
            applyAudience.run(p.audienceChange, p.id);
            audienceUpdated++;
          }
        }
      });
      run();

      console.log(
        `[category-lineage-backfill] APPLIED updated=${updated}, audienceUpdated=${audienceUpdated}, skipped=${skipped.length}`
      );

      return res.json({
        dryRun: false,
        projectId: projectId ?? "ALL",
        candidatesFound: candidates.length,
        updated,
        audienceUpdated,
        byCategory,
        skippedCount: skipped.length,
        noAncestorCount: noAncestor.length,
      });
    } catch (err: any) {
      console.error("[category-lineage-backfill] failed:", err);
      return res.status(500).json({ message: err.message || "Backfill failed" });
    }
  });

  // Marker status resync. Markers are pinned to the wall and outlive any single
  // inspection, but historically they were matched to records by defect_id. Because
  // Start Next Inspection clones each record into a NEW row with a NEW id, every pin
  // placed before the most recent roll-over still points at an old inspection's row,
  // so status changes made on the live row never reached the drawing.
  //
  // This walks every marker, resolves the LIVE row for its UID within the same project
  // (highest report_id, tie-broken on highest id), and rewrites the marker's status and
  // defect_id to match. Markers whose UID has no matching record are reported as
  // orphans and left untouched — those are the free-text pins, and we do not guess.
  // dryRun defaults to true; pass {"dryRun": false} to apply. Optional {"projectId": N}
  // narrows the scope, and {"elevationId": N} narrows it further to one drawing.
  app.post("/api/admin/marker-status-resync", async (req, res) => {
    try {
      const dryRun = req.body?.dryRun !== false;
      const projectId = req.body?.projectId != null ? Number(req.body.projectId) : null;
      const elevationId = req.body?.elevationId != null ? Number(req.body.elevationId) : null;
      // A record that is absent from the current inspection tells us nothing about what
      // is true on the wall today. Its last known row may be months old: on project 4,
      // 19 pins resolve to inspection 04 (30 April) with the current inspection being 10
      // (5 August). Rewriting a pin from that is a guess dressed up as a correction, so
      // by default we leave those alone and report them. Pass currentInspectionOnly:false
      // to accept last-known state regardless of age.
      const currentInspectionOnly = req.body?.currentInspectionOnly !== false;

      const markerRows = sqlite.prepare(`
        SELECT m.id, m.elevation_id, m.defect_id, m.defect_uid, m.status, e.project_id
        FROM markers m
        JOIN elevations e ON e.id = m.elevation_id
        WHERE (? IS NULL OR e.project_id = ?)
          AND (? IS NULL OR m.elevation_id = ?)
        ORDER BY e.project_id, m.elevation_id, m.id
      `).all(projectId, projectId, elevationId, elevationId) as Array<{
        id: number; elevation_id: number; defect_id: number | null;
        defect_uid: string; status: string; project_id: number;
      }>;

      // Live row for a UID: the newest report in that lineage, following any UID renames
      // recorded in legacy_id. Pins placed before the Stage 2 migration carry a name no
      // surviving row holds, so a plain uid match makes their lineage look like it ended.
      const aliasCache = new Map<string, string[]>();
      const aliasesFor = (projectId: number, uid: string): string[] => {
        const key = `${projectId}::${uid}`;
        let v = aliasCache.get(key);
        if (!v) {
          v = storage.resolveUidAliases(projectId, uid);
          aliasCache.set(key, v);
        }
        return v;
      };
      const findLive = (projectId: number, uid: string) => {
        const uids = aliasesFor(projectId, uid);
        const placeholders = uids.map(() => "?").join(", ");
        return sqlite.prepare(`
          SELECT id, uid, status, report_id
          FROM defects
          WHERE project_id = ? AND uid IN (${placeholders})
          ORDER BY report_id DESC, id DESC
          LIMIT 1
        `).get(projectId, ...uids) as
          { id: number; uid: string; status: string; report_id: number } | undefined;
      };

      // Latest report per project, used as the staleness reference.
      const latestReportByProject = new Map<number, number>();
      for (const row of sqlite.prepare(
        `SELECT project_id, MAX(id) AS latest FROM reports GROUP BY project_id`
      ).all() as Array<{ project_id: number; latest: number }>) {
        latestReportByProject.set(row.project_id, row.latest);
      }

      const planned: Array<{
        markerId: number; uid: string; projectId: number; elevationId: number;
        resolvedVia?: string;
        statusChange?: { from: string; to: string };
        relink?: { from: number | null; to: number };
      }> = [];
      const orphans: Array<{ markerId: number; uid: string; projectId: number }> = [];
      const stale: Array<{
        markerId: number; uid: string; projectId: number;
        lastSeenReport: number; currentReport: number; markerStatus: string; lastKnownStatus: string;
      }> = [];
      let alreadyCorrect = 0;

      for (const m of markerRows) {
        const live = findLive(m.project_id, m.defect_uid);
        if (!live) {
          orphans.push({ markerId: m.id, uid: m.defect_uid, projectId: m.project_id });
          continue;
        }
        const currentReport = latestReportByProject.get(m.project_id);
        const isStale = currentReport != null && live.report_id !== currentReport;
        if (isStale && currentInspectionOnly) {
          stale.push({
            markerId: m.id, uid: m.defect_uid, projectId: m.project_id,
            lastSeenReport: live.report_id, currentReport,
            markerStatus: m.status, lastKnownStatus: live.status,
          });
          continue;
        }

        const statusChanged = live.status !== m.status;
        const relinkNeeded = live.id !== m.defect_id;
        if (!statusChanged && !relinkNeeded) { alreadyCorrect++; continue; }
        planned.push({
          markerId: m.id,
          uid: m.defect_uid,
          ...(live.uid !== m.defect_uid ? { resolvedVia: `rename -> ${live.uid}` } : {}),
          projectId: m.project_id,
          elevationId: m.elevation_id,
          ...(statusChanged ? { statusChange: { from: m.status, to: live.status } } : {}),
          ...(relinkNeeded ? { relink: { from: m.defect_id, to: live.id } } : {}),
        });
      }

      const byTransition: Record<string, number> = {};
      for (const p of planned) {
        if (!p.statusChange) continue;
        const key = `${p.statusChange.from} -> ${p.statusChange.to}`;
        byTransition[key] = (byTransition[key] || 0) + 1;
      }

      console.log(
        `[marker-status-resync] dryRun=${dryRun}, projectId=${projectId ?? "ALL"}, ` +
        `elevationId=${elevationId ?? "ALL"}, markers=${markerRows.length}, ` +
        `planned=${planned.length}, stale=${stale.length}, orphans=${orphans.length}, ` +
        `alreadyCorrect=${alreadyCorrect}`
      );

      if (dryRun) {
        return res.json({
          dryRun: true,
          projectId: projectId ?? "ALL",
          elevationId: elevationId ?? "ALL",
          markersExamined: markerRows.length,
          alreadyCorrect,
          plannedUpdates: planned.length,
          statusChanges: planned.filter((p) => p.statusChange).length,
          relinksOnly: planned.filter((p) => !p.statusChange && p.relink).length,
          resolvedThroughRename: planned.filter((p) => p.resolvedVia).length,
          byTransition,
          currentInspectionOnly,
          staleCount: stale.length,
          staleSample: stale.slice(0, 25),
          orphanCount: orphans.length,
          orphanSample: orphans.slice(0, 25),
          sample: planned.slice(0, 25),
        });
      }

      // Re-read each marker inside the transaction so a pin edited between the plan and
      // the apply is not clobbered by a stale value.
      const recheck = sqlite.prepare(`SELECT status, defect_id FROM markers WHERE id = ?`);
      const applyStatus = sqlite.prepare(`UPDATE markers SET status = ?, defect_id = ? WHERE id = ?`);
      const applyRelink = sqlite.prepare(`UPDATE markers SET defect_id = ? WHERE id = ?`);
      const skipped: number[] = [];
      let statusUpdated = 0;
      let relinked = 0;

      const run = sqlite.transaction(() => {
        for (const p of planned) {
          const live = recheck.get(p.markerId) as { status: string; defect_id: number | null } | undefined;
          if (!live) { skipped.push(p.markerId); continue; }
          if (p.statusChange) {
            if (live.status !== p.statusChange.from) { skipped.push(p.markerId); continue; }
            applyStatus.run(p.statusChange.to, p.relink ? p.relink.to : live.defect_id, p.markerId);
            statusUpdated++;
            if (p.relink) relinked++;
          } else if (p.relink) {
            applyRelink.run(p.relink.to, p.markerId);
            relinked++;
          }
        }
      });
      run();

      console.log(
        `[marker-status-resync] APPLIED statusUpdated=${statusUpdated}, relinked=${relinked}, skipped=${skipped.length}`
      );

      return res.json({
        dryRun: false,
        projectId: projectId ?? "ALL",
        elevationId: elevationId ?? "ALL",
        markersExamined: markerRows.length,
        statusUpdated,
        relinked,
        skippedCount: skipped.length,
        currentInspectionOnly,
        staleCount: stale.length,
        orphanCount: orphans.length,
        byTransition,
      });
    } catch (err: any) {
      console.error("[marker-status-resync] failed:", err);
      return res.status(500).json({ message: err.message || "Resync failed" });
    }
  });

  // One-off legacy photo dedup cleanup for project 5. Removes spurious null-origin
  // "twin" photo rows that duplicate a real carried row sharing the same
  // (defect_id, slot) but with a non-null origin_report_id. A null-origin row is
  // ONLY deletable when such a sibling exists — a sole photo for its slot is never
  // touched. Scope is hardcoded to project 5; dryRun defaults to true (fail-safe).
  app.post("/api/admin/photo-dedup-cleanup", async (req, res) => {
    const PROJECT_ID = 5;
    try {
      // Fail-safe: only an explicit dryRun:false performs deletes.
      const dryRun = req.body?.dryRun !== false;

      // Candidates: null-origin photos under project 5, with defect uid for reporting.
      const candidates = sqlite.prepare(
        `SELECT p.id, p.defect_id, p.slot, p.filename, d.uid AS defect_uid
         FROM photos p
         JOIN defects d ON d.id = p.defect_id
         WHERE d.project_id = ? AND p.origin_report_id IS NULL
         ORDER BY p.defect_id, p.slot, p.id`
      ).all(PROJECT_ID) as {
        id: number; defect_id: number; slot: string; filename: string; defect_uid: string;
      }[];

      const findSibling = sqlite.prepare(
        `SELECT id FROM photos
         WHERE defect_id = ? AND slot = ? AND origin_report_id IS NOT NULL
         ORDER BY id ASC LIMIT 1`
      );

      const toDelete: {
        id: number; defect_id: number; defect_uid: string; slot: string;
        filename: string; sibling_id: number;
      }[] = [];
      const skipped: {
        id: number; defect_id: number; defect_uid: string; slot: string; filename: string;
      }[] = [];

      for (const c of candidates) {
        const sibling = findSibling.get(c.defect_id, c.slot) as { id: number } | undefined;
        if (sibling) {
          toDelete.push({
            id: c.id, defect_id: c.defect_id, defect_uid: c.defect_uid,
            slot: c.slot, filename: c.filename, sibling_id: sibling.id,
          });
        } else {
          skipped.push({
            id: c.id, defect_id: c.defect_id, defect_uid: c.defect_uid,
            slot: c.slot, filename: c.filename,
          });
        }
      }

      console.log(`[photo-dedup-cleanup] dryRun=${dryRun}, candidatesFound=${candidates.length}`);

      if (dryRun) {
        const summary = {
          dryRun: true,
          dryRunCount: toDelete.length,
          candidates: toDelete,
          skipped,
        };
        console.log("[photo-dedup-cleanup]", JSON.stringify(summary));
        return res.json(summary);
      }

      // Live run — all DB deletes in a single transaction. Per-row we RE-CHECK the
      // sibling inside the transaction (don't trust the pre-select) so a concurrent
      // write can never let us delete the sole photo for a (defect_id, slot).
      const fileErrors: { id: number; filename: string; error: string }[] = [];
      let deletedRows = 0;
      let deletedFiles = 0;

      const delRow = sqlite.prepare(`DELETE FROM photos WHERE id = ?`);

      const runDeletes = sqlite.transaction(() => {
        for (const row of toDelete) {
          const sibling = findSibling.get(row.defect_id, row.slot) as { id: number } | undefined;
          if (!sibling) {
            // Safety net: sibling vanished since pre-select — never delete a sole photo.
            console.warn(
              `[photo-dedup-cleanup] skip id=${row.id} defect=${row.defect_uid} slot=${row.slot}: no non-null sibling at delete time`
            );
            skipped.push({
              id: row.id, defect_id: row.defect_id, defect_uid: row.defect_uid,
              slot: row.slot, filename: row.filename,
            });
            continue;
          }

          delRow.run(row.id);
          deletedRows++;

          // Best-effort file unlink — must NEVER throw out of the transaction.
          let unlinkResult: string;
          try {
            fs.unlinkSync(path.join(uploadDir, row.filename));
            deletedFiles++;
            unlinkResult = "deleted";
          } catch (err: any) {
            if (err?.code === "ENOENT") {
              unlinkResult = "missing (ENOENT)";
            } else {
              unlinkResult = `error: ${err?.message || String(err)}`;
              fileErrors.push({ id: row.id, filename: row.filename, error: err?.message || String(err) });
            }
          }

          console.log(
            `[photo-dedup-cleanup] deleted row id=${row.id} defect=${row.defect_uid} slot=${row.slot} file=${row.filename} unlink=${unlinkResult}`
          );
        }
      });
      runDeletes();

      const summary = {
        dryRun: false,
        dryRunCount: toDelete.length,
        deletedRows,
        deletedFiles,
        skipped,
        fileErrors,
      };
      console.log("[photo-dedup-cleanup]", JSON.stringify(summary));
      res.json(summary);
    } catch (err: any) {
      console.error("Error in photo-dedup-cleanup:", err);
      res.status(500).json({ message: err.message || "Failed to run photo dedup cleanup" });
    }
  });

  // ==================== UID MIGRATION PREVIEW (Stage 1 — READ ONLY) ====================
  // PREVIEW ONLY. This endpoint writes NOTHING. It computes what the UID migration
  // WOULD produce. Stage 2 (apply) is gated on explicit user approval and is NOT
  // implemented. Project-general: all config flows from the project record.
  app.get("/api/admin/uid-migration-preview", async (req, res) => {
    try {
      const projectId = Number(req.query.projectId);
      if (!projectId) return res.status(400).json({ message: "projectId query param required" });

      const project = sqlite.prepare(`SELECT * FROM projects WHERE id = ?`).get(projectId) as any;
      if (!project) {
        // Unknown project — return an empty, well-formed preview (generality requirement).
        return res.json({
          projectId, projectName: null,
          locationDimensions: getLocationDimensions(null),
          uidProtocol: null, rows: [],
          summary: { totalRows: 0, uniqueLegacyIds: 0, rowsWhereProposedDiffersFromLegacy: 0, duplicateLegacyIdGroups: 0,
            duplicateResolutionStrategy: "Keep latest inspection's row as canonical; mark older copies as legacy duplicates" },
        });
      }

      const locationDimensions = getLocationDimensions(project.location_dimensions);
      // Which UID parts are enabled for this project (blank-allowed config from b166a50).
      let enabled: Record<string, boolean> = { elevation: true, drop: true, level: true, workType: true };
      try { enabled = { ...enabled, ...JSON.parse(project.enabled_uid_parts || "{}") }; } catch {}

      // Build a human-readable protocol string from the project's location dims + work type + seq.
      const protocolSegments = [
        ...locationDimensions.filter((d) => enabled[d] !== false),
        ...(enabled.workType !== false ? ["workType"] : []),
        "seq",
      ];
      const uidProtocol = protocolSegments.map((s) => `{${s}}`).join("-");

      // Pull all defects for the project, joined with their report's inspection metadata.
      const defectRows = sqlite.prepare(
        `SELECT d.id, d.uid, d.record_type, d.status, d.report_id,
                d.elevation_code, d.drop_code, d.level_code, d.work_type_code, d.seq_number,
                d.location_structured,
                r.inspection_number, r.created_at AS report_created_at
         FROM defects d
         LEFT JOIN reports r ON r.id = d.report_id
         WHERE d.project_id = ?
         ORDER BY d.id`
      ).all(projectId) as any[];

      // Group rows by their current UID (the "legacy" id, since defects are cloned per
      // inspection sharing a UID). The LATEST inspection's row is canonical.
      const groups = new Map<string, any[]>();
      for (const d of defectRows) {
        const key = d.uid || "";
        if (!groups.has(key)) groups.set(key, []);
        groups.get(key)!.push(d);
      }
      // Determine the canonical (latest) row per group by report createdAt, then defect id.
      const canonicalIdByUid = new Map<string, number>();
      let duplicateGroupCount = 0;
      groups.forEach((list, uid) => {
        if (list.length > 1) duplicateGroupCount++;
        const sorted = list.slice().sort((a, b) => {
          const ta = a.report_created_at || ""; const tb = b.report_created_at || "";
          if (ta !== tb) return ta < tb ? 1 : -1; // latest first
          return b.id - a.id;
        });
        canonicalIdByUid.set(uid, sorted[0].id);
      });

      // Inspection label lookup for duplicate notes.
      const inspLabel = (d: any) => d.inspection_number ? `Insp-${d.inspection_number}` : `report ${d.report_id ?? "?"}`;
      const canonicalRowFor = (uid: string) => groups.get(uid)!.find((x) => x.id === canonicalIdByUid.get(uid));

      let changedCount = 0;
      const rows = defectRows.map((d) => {
        const proposedUid = assembleProposedUid(d, locationDimensions, enabled);
        const legacyId = d.uid; // current stored UID is what would become legacy on apply
        const changed = proposedUid !== legacyId;
        if (changed) changedCount++;
        const isCanonical = canonicalIdByUid.get(d.uid) === d.id;
        const isDuplicate = (groups.get(d.uid)?.length || 0) > 1 && !isCanonical;
        let notes: string | null = null;
        if (isDuplicate) {
          const canon = canonicalRowFor(d.uid);
          notes = `Duplicate of canonical row in ${inspLabel(canon)} (defect ${canon.id}); will be marked as archived/historical on apply`;
        }
        // Location object from the project's declared dimensions.
        const location: Record<string, string> = {};
        let locStruct: Record<string, any> = {};
        try { locStruct = JSON.parse(d.location_structured || "{}"); } catch {}
        for (const dim of locationDimensions) {
          if (locStruct[dim] != null && String(locStruct[dim]).trim() !== "") location[dim] = String(locStruct[dim]);
        }
        return {
          defectId: d.id,
          legacyId,
          proposedUid,
          location,
          workType: d.work_type_code || null,
          type: d.record_type === "observation" ? "Observation" : "Defect",
          status: computeDisplayStatus(d.status),
          changed,
          duplicateLegacyId: isDuplicate,
          notes,
        };
      });

      res.json({
        projectId,
        projectName: project.name,
        locationDimensions,
        uidProtocol,
        rows,
        summary: {
          totalRows: rows.length,
          uniqueLegacyIds: groups.size,
          rowsWhereProposedDiffersFromLegacy: changedCount,
          duplicateLegacyIdGroups: duplicateGroupCount,
          duplicateResolutionStrategy: "Keep latest inspection's row as canonical; mark older copies as legacy duplicates",
        },
      });
    } catch (err: any) {
      console.error("Error in uid-migration-preview:", err);
      res.status(500).json({ message: err.message || "Failed to build preview" });
    }
  });

  // ==================== UID MIGRATION APPLY (Stage 2 — WRITES) ====================
  // Shared loader: builds the per-project migration plan (canonical vs duplicate rows,
  // proposed UID, status transitions). Pure read — used by BOTH the apply endpoint and
  // the CSV export so they can never disagree. Mirrors the Stage 1 preview's compute logic.
  function buildMigrationPlan(projectId: number) {
    const project = sqlite.prepare(`SELECT * FROM projects WHERE id = ?`).get(projectId) as any;
    if (!project) return null;

    const locationDimensions = getLocationDimensions(project.location_dimensions);
    let enabled: Record<string, boolean> = { elevation: true, drop: true, level: true, workType: true };
    try { enabled = { ...enabled, ...JSON.parse(project.enabled_uid_parts || "{}") }; } catch {}

    const defectRows = sqlite.prepare(
      `SELECT d.id, d.uid, d.legacy_id, d.record_type, d.status, d.report_id,
              d.elevation_code, d.drop_code, d.level_code, d.work_type_code, d.seq_number,
              d.location_structured, d.inspection_opened,
              r.inspection_number, r.created_at AS report_created_at
       FROM defects d
       LEFT JOIN reports r ON r.id = d.report_id
       WHERE d.project_id = ?
       ORDER BY d.id`
    ).all(projectId) as any[];

    // Group by the original legacy UID. Pre-apply that's the current uid; post-apply we
    // group by stored legacy_id (which canonical rows had set to their original UID) so a
    // group whose canonical row was renamed stays intact for the CSV export.
    // Canonical = the latest inspection's row: primary key max(inspection_opened); fallback
    // to the latest report join (report created_at, then defect id) when missing/tied.
    const groupKeyOf = (d: any): string =>
      (d.legacy_id != null && String(d.legacy_id).trim() !== "" ? d.legacy_id : d.uid) || "";
    const groups = new Map<string, any[]>();
    for (const d of defectRows) {
      const key = groupKeyOf(d);
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key)!.push(d);
    }
    const canonicalIdByUid = new Map<string, number>();
    groups.forEach((list, uid) => {
      const sorted = list.slice().sort((a, b) => {
        const ia = a.inspection_opened != null ? Number(a.inspection_opened) : -Infinity;
        const ib = b.inspection_opened != null ? Number(b.inspection_opened) : -Infinity;
        if (ia !== ib) return ib - ia; // highest inspection first
        const ta = a.report_created_at || ""; const tb = b.report_created_at || "";
        if (ta !== tb) return ta < tb ? 1 : -1; // latest report first
        return b.id - a.id;
      });
      canonicalIdByUid.set(uid, sorted[0].id);
    });

    // Build per-row plan entries.
    const plan = defectRows.map((d) => {
      const gk = groupKeyOf(d);
      const isCanonical = canonicalIdByUid.get(gk) === d.id;
      const isDuplicate = (groups.get(gk)?.length || 0) > 1 && !isCanonical;
      const currentUid = d.uid;
      // Original legacy id: once applied, the stored legacy_id holds the original UID
      // (canonical rows had their uid rewritten). Pre-apply it's the current uid.
      const legacyId = d.legacy_id != null && String(d.legacy_id).trim() !== "" ? d.legacy_id : currentUid;
      const proposedUid = assembleProposedUid(d, locationDimensions, enabled);
      const statusBefore = d.status;
      let newUid = currentUid;
      let newStatus = statusBefore;
      if (isCanonical) {
        newUid = proposedUid; // canonical rows take the proposed UID (even if unchanged)
      } else {
        // Duplicate carryover: keep UID. "open" → "archived"; "complete" stays (maps to Closed).
        if (statusBefore === "open") newStatus = "archived";
      }
      return {
        defectId: d.id,
        legacyId,                    // becomes / is the legacy_id for every migrated row
        currentUid,
        proposedUid,
        newUid,
        isCanonical,
        isDuplicateCarryover: isDuplicate,
        statusBefore,
        newStatus,
        statusBeforeDisplay: computeDisplayStatus(statusBefore),
        statusAfterDisplay: computeDisplayStatus(newStatus),
        inspectionNumber: d.inspection_number ?? "",
        locationStructured: d.location_structured || "",
      };
    });

    return { project, locationDimensions, plan, groups, canonicalIdByUid };
  }

  // POST /api/admin/uid-migration-apply — APPLIES the UID migration for a project.
  // Body: { projectId: number, confirm: true }. Idempotent: a no-op if already applied.
  // No multi-statement transaction is relied upon — the meta marker is written LAST so a
  // partial apply is detectable and the endpoint can be safely re-run to finish.
  app.post("/api/admin/uid-migration-apply", async (req, res) => {
    try {
      const projectId = Number(req.body?.projectId);
      const confirm = req.body?.confirm;
      if (!projectId) return res.status(400).json({ message: "projectId required in body" });
      {
        const pr = sqlite.prepare(`SELECT uid_format FROM projects WHERE id = ?`).get(projectId) as any;
        if (parseUidFormat(pr?.uid_format)) {
          return res.status(400).json({ message: "This project uses its own UID format; the standard UID migration does not apply" });
        }
      }
      if (confirm !== true) return res.status(400).json({ message: "confirm:true required in body" });

      const appliedKey = `uid_migration_applied_project_${projectId}`;
      const existing = sqlite.prepare(`SELECT value FROM meta WHERE key = ?`).get(appliedKey) as
        { value: string } | undefined;
      if (existing) {
        let prior: any = {};
        try { prior = JSON.parse(existing.value); } catch {}
        return res.json({ ok: true, alreadyApplied: true, ...prior });
      }

      const built = buildMigrationPlan(projectId);
      if (!built) return res.status(404).json({ message: "Project not found" });
      const { plan } = built;

      const updCanonical = sqlite.prepare(`UPDATE defects SET legacy_id = ?, uid = ? WHERE id = ?`);
      const updDuplicate = sqlite.prepare(`UPDATE defects SET legacy_id = ?, status = ? WHERE id = ?`);

      let canonicalRowsChanged = 0;
      let canonicalRowsUnchanged = 0;
      let duplicateRowsArchived = 0;
      let duplicateRowsClosed = 0;

      // Apply row writes. The meta marker is written AFTER all row updates so a crash
      // mid-loop leaves no marker and the endpoint can be re-run safely.
      const applyAll = sqlite.transaction(() => {
        for (const p of plan) {
          if (p.isDuplicateCarryover) {
            updDuplicate.run(p.legacyId, p.newStatus, p.defectId);
            if (p.statusBefore === "complete") duplicateRowsClosed++;
            else if (p.newStatus === "archived") duplicateRowsArchived++;
          } else {
            // Canonical rows (incl. singleton groups) take the proposed UID.
            updCanonical.run(p.legacyId, p.newUid, p.defectId);
            if (p.newUid !== p.legacyId) canonicalRowsChanged++; else canonicalRowsUnchanged++;
          }
        }
      });
      applyAll();

      const summary = {
        totalRowsMigrated: plan.length,
        canonicalRowsChanged,
        canonicalRowsUnchanged,
        duplicateRowsArchived,
        duplicateRowsClosed,
      };
      const appliedAt = new Date().toISOString();

      // Snapshot the exact old→new mapping (with TRUE before/after status) at apply time.
      // After apply the live rows no longer carry the original status, so the CSV endpoint
      // serves this snapshot for an accurate historical record.
      const mappingSnapshot = plan.map((p) => ({
        defectId: p.defectId,
        projectId,
        legacyId: p.legacyId,
        newUid: p.newUid,
        isCanonical: p.isCanonical,
        isDuplicateCarryover: p.isDuplicateCarryover,
        statusBefore: p.statusBeforeDisplay,
        statusAfter: p.statusAfterDisplay,
        inspectionNumber: p.inspectionNumber,
        locationStructured: p.locationStructured,
      }));

      // Write the marker rows LAST.
      sqlite.prepare(`INSERT OR REPLACE INTO meta (key, value) VALUES (?, ?)`)
        .run(`uid_migration_mapping_project_${projectId}`, JSON.stringify(mappingSnapshot));
      sqlite.prepare(`INSERT OR REPLACE INTO meta (key, value) VALUES (?, ?)`)
        .run(`uid_migration_applied_at_${projectId}`, appliedAt);
      sqlite.prepare(`INSERT OR REPLACE INTO meta (key, value) VALUES (?, ?)`)
        .run(appliedKey, JSON.stringify({ appliedAt, summary }));

      res.json({ ok: true, alreadyApplied: false, appliedAt, summary });
    } catch (err: any) {
      console.error("Error in uid-migration-apply:", err);
      res.status(500).json({ message: err.message || "Failed to apply migration" });
    }
  });

  // GET /api/admin/uid-migration-export.csv?projectId=4 — downloadable old→new mapping.
  // Reflects the CURRENT DB state via the shared plan builder (after apply, canonical
  // rows already carry their new UID / legacy_id, so newUid === current uid).
  app.get("/api/admin/uid-migration-export.csv", async (req, res) => {
    try {
      const projectId = Number(req.query.projectId);
      if (!projectId) return res.status(400).json({ message: "projectId query param required" });

      const header = [
        "defectId", "projectId", "legacyId", "newUid", "isCanonical", "isDuplicateCarryover",
        "statusBefore", "statusAfter", "inspectionNumber", "locationStructured",
      ];
      const esc = escapeCsvField;

      // Prefer the snapshot written at apply time (true before/after status). Fall back to a
      // live computation (pre-apply preview, or older applies without a snapshot).
      const snapRow = sqlite.prepare(`SELECT value FROM meta WHERE key = ?`)
        .get(`uid_migration_mapping_project_${projectId}`) as { value: string } | undefined;
      let rows: any[];
      if (snapRow) {
        try { rows = JSON.parse(snapRow.value); } catch { rows = []; }
      } else {
        const built = buildMigrationPlan(projectId);
        if (!built) return res.status(404).json({ message: "Project not found" });
        rows = built.plan.map((p) => ({
          defectId: p.defectId,
          projectId,
          legacyId: p.legacyId,
          newUid: p.newUid,
          isCanonical: p.isCanonical,
          isDuplicateCarryover: p.isDuplicateCarryover,
          statusBefore: p.statusBeforeDisplay,
          statusAfter: p.statusAfterDisplay,
          inspectionNumber: p.inspectionNumber,
          locationStructured: p.locationStructured,
        }));
      }

      const lines = [header.join(",")];
      for (const p of rows) {
        lines.push([
          p.defectId,
          p.projectId,
          p.legacyId,
          p.newUid,
          p.isCanonical ? "true" : "false",
          p.isDuplicateCarryover ? "true" : "false",
          p.statusBefore,
          p.statusAfter,
          p.inspectionNumber,
          p.locationStructured,
        ].map(esc).join(","));
      }
      const csv = lines.join("\n");
      res.setHeader("Content-Type", "text/csv; charset=utf-8");
      res.setHeader("Content-Disposition", `attachment; filename="uid-migration-project-${projectId}.csv"`);
      res.send(csv);
    } catch (err: any) {
      console.error("Error in uid-migration-export:", err);
      res.status(500).json({ message: err.message || "Failed to export CSV" });
    }
  });

  // ==================== SHARE LINKS ====================
  app.post("/api/reports/:reportId/share-links", async (req, res) => {
    const { randomBytes } = await import("crypto");
    const token = randomBytes(24).toString("hex");
    const link = await storage.createShareLink({
      token,
      reportId: Number(req.params.reportId),
      recipientName: req.body.recipientName || "",
      createdAt: new Date().toISOString(),
    });
    res.status(201).json(link);
  });

  app.get("/api/reports/:reportId/share-links", async (req, res) => {
    const links = await storage.getShareLinksByReport(Number(req.params.reportId));
    res.json(links);
  });

  app.delete("/api/share-links/:id", async (req, res) => {
    await storage.deleteShareLink(Number(req.params.id));
    res.json({ ok: true });
  });

  // PUBLIC: read-only shared report
  app.get("/api/share/:token", async (req, res) => {
    const link = await storage.getShareLinkByToken(req.params.token);
    if (!link) return res.status(404).json({ message: "Share link not found" });
    const report = await storage.getReport(link.reportId);
    if (!report) return res.status(404).json({ message: "Report not found" });
    const project = await storage.getProject(report.projectId);
    if (!project) return res.status(404).json({ message: "Project not found" });
    const reportDefects = await storage.getDefectsByReport(report.id);
    const defectsWithPhotos = await Promise.all(reportDefects.map(async (d) => {
      const photos = await storage.getPhotosByDefect(d.id);
      return { ...d, photos };
    }));
    res.json({
      recipientName: link.recipientName,
      sharedAt: link.createdAt,
      project: { name: project.name, address: project.address, client: project.client, inspector: (report as any).inspector || project.inspector, afcReference: (project as any).afcReference },
      report,
      defects: defectsWithPhotos,
    });
  });

  // PUBLIC: photos via share token
  app.get("/api/share/:token/photo/:filename", async (req, res) => {
    const link = await storage.getShareLinkByToken(req.params.token);
    if (!link) return res.status(404).send("Not found");
    const defects = await storage.getDefectsByReport(link.reportId);
    const photoFilenames = new Set<string>();
    for (const d of defects) {
      const photos = await storage.getPhotosByDefect(d.id);
      photos.forEach((p) => photoFilenames.add(p.filename));
    }
    if (!photoFilenames.has(req.params.filename)) return res.status(404).send("Not found");
    const filePath = path.join(uploadDir, req.params.filename);
    if (!fs.existsSync(filePath)) return res.status(404).send("Not found");
    res.sendFile(filePath);
  });

  return httpServer;
}
