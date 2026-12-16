// Snaggi: which project each API request touches (see server/auth.ts).
import type { Express } from "express";
import { registerAuth, type ProjectRule, type BodyRule } from "./auth";
import { sqlite } from "./storage";

const N = "(\\d+)";
const rule = (prefix: string, sql: string): ProjectRule => ({ re: new RegExp(`^/api/${prefix}/${N}(?:/|$)`), sql });
const fileRule = (prefix: string): ProjectRule => ({
  re: new RegExp(`^/api/${prefix}/([^/]+)$`),
  sql: `WITH v(f) AS (SELECT ?) SELECT COALESCE(
    (SELECT COALESCE(d.project_id, r.project_id) FROM photos p LEFT JOIN defects d ON d.id = p.defect_id LEFT JOIN reports r ON r.id = p.report_id WHERE p.filename = (SELECT f FROM v) LIMIT 1),
    (SELECT project_id FROM elevations WHERE filename = (SELECT f FROM v) LIMIT 1),
    (SELECT c.project_id FROM checklist_photos cp JOIN inspection_checklists c ON c.id = cp.checklist_id WHERE cp.filename = (SELECT f FROM v) LIMIT 1)
  ) AS p`,
});

const PATH_RULES: ProjectRule[] = [
  rule("projects", `SELECT id FROM projects WHERE id = ?`),
  rule("reports", `SELECT project_id FROM reports WHERE id = ?`),
  rule("defects", `SELECT project_id FROM defects WHERE id = ?`),
  rule("defect-locations", `SELECT d.project_id FROM defect_locations l JOIN defects d ON d.id = l.defect_id WHERE l.id = ?`),
  rule("elevations", `SELECT project_id FROM elevations WHERE id = ?`),
  rule("markers", `SELECT e.project_id FROM markers m JOIN elevations e ON e.id = m.elevation_id WHERE m.id = ?`),
  rule("instructions", `SELECT project_id FROM project_instructions WHERE id = ?`),
  rule("photos", `SELECT COALESCE(d.project_id, r.project_id) FROM photos p LEFT JOIN defects d ON d.id = p.defect_id LEFT JOIN reports r ON r.id = p.report_id WHERE p.id = ?`),
  rule("checklists", `SELECT project_id FROM inspection_checklists WHERE id = ?`),
  rule("checklist-photos", `SELECT c.project_id FROM checklist_photos cp JOIN inspection_checklists c ON c.id = cp.checklist_id WHERE cp.id = ?`),
  rule("narrative-holds", `SELECT project_id FROM narrative_holds WHERE id = ?`),
  rule("bracket-actions", `SELECT project_id FROM bracket_actions WHERE id = ?`),
  rule("bracket-reviews", `SELECT project_id FROM bracket_reviews WHERE id = ?`),
  rule("share-links", `SELECT r.project_id FROM share_links s JOIN reports r ON r.id = s.report_id WHERE s.id = ?`),
  { re: new RegExp(`^/api/admin/migration-preview/${N}`), sql: `SELECT id FROM projects WHERE id = ?` },
  fileRule("uploads"),
  fileRule("thumbs"),
];

const BODY_RULES: BodyRule[] = [
  { field: "projectId", sql: `SELECT id FROM projects WHERE id = ?` },
  { field: "reportId", sql: `SELECT project_id FROM reports WHERE id = ?` },
];

export function registerAccess(app: Express) {
  registerAuth(app, {
    db: sqlite,
    appName: "Snaggi",
    ownerEmails: ["lana.m.angel@outlook.com", "goozywooze@gmail.com"],
    pathRules: PATH_RULES,
    bodyRules: BODY_RULES,
    // Client share links (and their photos) and static public files stay open.
    isPublic: (path) => path.startsWith("/api/share/") || path.startsWith("/api/public/"),
    isAdminOnly: (path) => path.startsWith("/api/admin/"),
  });
}
