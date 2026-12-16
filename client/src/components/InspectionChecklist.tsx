// Inspection checklist panel on the inspection page (e.g. Façade reclad – VMU/PMU
// preparation). Witnessed / Not witnessed, then Satisfactory / Not satisfactory. A Not
// satisfactory answer raises a normal record for the location (ID05-06) so it carries
// forward until closed. Acceptance criteria are shown here for the inspector only.
import { useEffect, useMemo, useRef, useState } from "react";
import { useQuery, useMutation } from "@tanstack/react-query";
import { Link } from "wouter";
import { queryClient, apiRequest } from "@/lib/queryClient";
import { Card } from "@/components/ui/card";
import { Button } from "@/components/ui/button";
import { Badge } from "@/components/ui/badge";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Textarea } from "@/components/ui/textarea";
import { Checkbox } from "@/components/ui/checkbox";
import { useToast } from "@/hooks/use-toast";
import { DictationButton } from "@/components/DictationButton";
import { ChevronDown, ChevronRight, Info, Plus, ClipboardCheck, X, ExternalLink, Loader2, Camera } from "lucide-react";
import {
  CHECKLIST_TEMPLATES, templatesForProject, getChecklistTemplate, entryKey, emptyEntry, measurementWithin, itemCode, itemLabel, needsPhoto,
  type InspectionChecklist as Checklist, type ChecklistItem, type ChecklistEntry, type ChecklistTemplate, type ChecklistPhoto,
} from "@shared/checklists";

const API_BASE = "__PORT_5000__".startsWith("__") ? "" : "__PORT_5000__";

const ROLES = ["Contractor", "Consultant", "Client", "Project Manager", "Facility Manager"];

type Props = { projectId: number; reportId: number; defects: any[] };

export function InspectionChecklistPanel({ projectId, reportId, defects }: Props) {
  const { toast } = useToast();
  const qk = [`/api/reports/${reportId}/checklist`];
  const { data: checklist, isLoading } = useQuery<Checklist | null>({ queryKey: qk });
  const [open, setOpen] = useState(true);

  const patch = useMutation({
    mutationFn: async (body: any) => (await apiRequest("PATCH", `/api/checklists/${checklist!.id}`, body)).json(),
    onSuccess: (cl) => queryClient.setQueryData(qk, cl),
    onError: (e: any) => toast({ title: "Not saved", description: e.message, variant: "destructive" }),
  });

  if (isLoading) return null;

  if (!checklist) return null;

  const tpl = getChecklistTemplate(checklist.templateKey);
  if (!tpl) return null;

  const visible = (i: ChecklistItem) => !i.installOnly || checklist.installObserved;
  const visitItems = tpl.items.filter((i) => i.scope === "visit" && visible(i));
  const locItems = tpl.items.filter((i) => i.scope === "location" && visible(i));
  const done = (i: ChecklistItem, loc: string) => {
    const k = entryKey(i, loc);
    const e = checklist.entries[k];
    const hasPhoto = (checklist.photos || []).some((p) => p.entryKey === k);
    return !!e && (e.witnessed === "not_witnessed" || (e.witnessed === "witnessed" && !!e.outcome && hasPhoto));
  };
  const total = visitItems.length + locItems.length * checklist.locations.length;
  const completed = visitItems.filter((i) => done(i, "")).length
    + checklist.locations.reduce((n, l) => n + locItems.filter((i) => done(i, l)).length, 0);

  return (
    <Card className="p-4 mb-6" data-testid="checklist-panel">
      <button className="flex w-full items-center gap-2 text-left" onClick={() => setOpen((v) => !v)}>
        {open ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
        <ClipboardCheck className="w-4 h-4 text-muted-foreground" />
        <span className="text-sm font-semibold flex-1">{tpl.name}</span>
        <Badge variant="secondary" className="text-[11px]">{completed} / {total} answered</Badge>
      </button>
      {open && (
        <div className="mt-4 space-y-5">
          <label className="flex items-center gap-2 text-sm cursor-pointer">
            <Checkbox
              checked={checklist.installObserved}
              onCheckedChange={(v) => patch.mutate({ installObserved: !!v })}
              data-testid="checkbox-install-observed"
            />
            Installation observed on this visit
            <span className="text-xs text-muted-foreground">(shows items {Array.from(new Set(tpl.items.filter((i) => i.installOnly).map((i) => i.no))).join(", ")})</span>
          </label>

          <div>
            <div className="text-xs font-semibold uppercase tracking-wide text-muted-foreground mb-2">Site-wide</div>
            <div className="space-y-2">
              {visitItems.map((it) => (
                <ItemRow key={it.key} tpl={tpl} item={it} location="" checklist={checklist} defects={defects}
                  projectId={projectId} reportId={reportId} onPatch={(b) => patch.mutate(b)} />
              ))}
            </div>
          </div>

          <Locations tpl={tpl} checklist={checklist} items={locItems} defects={defects} projectId={projectId} reportId={reportId}
            onPatch={(b) => patch.mutate(b)} done={done} />
        </div>
      )}
    </Card>
  );
}

function Locations({ tpl, checklist, items, defects, projectId, reportId, onPatch, done }: {
  tpl: ChecklistTemplate; checklist: Checklist; items: ChecklistItem[]; defects: any[]; projectId: number; reportId: number;
  onPatch: (b: any) => void; done: (i: ChecklistItem, loc: string) => boolean;
}) {
  const [newLoc, setNewLoc] = useState("");
  const [expanded, setExpanded] = useState<string | null>(checklist.locations[0] ?? null);
  const add = () => {
    const v = newLoc.trim();
    if (!v) return;
    onPatch({ addLocation: v });
    const m = /^(?:id)?\s*(\d{1,3})$/i.exec(v);
    setExpanded(m ? `ID${m[1].padStart(2, "0")}` : v.toUpperCase());
    setNewLoc("");
  };
  return (
    <div>
      <div className="text-xs font-semibold uppercase tracking-wide text-muted-foreground mb-2">Locations</div>
      <div className="flex gap-2 mb-3">
        <Input value={newLoc} onChange={(e) => setNewLoc(e.target.value)} placeholder="Location ID, e.g. ID05"
          className="max-w-[220px]" onKeyDown={(e) => { if (e.key === "Enter") add(); }} data-testid="input-add-location" />
        <Button variant="secondary" onClick={add} disabled={!newLoc.trim()} data-testid="button-add-location">
          <Plus className="w-4 h-4 mr-1" /> Add location
        </Button>
      </div>
      {checklist.locations.length === 0 && (
        <div className="text-xs text-muted-foreground">Add each VMU/PMU location being checked. Items {Array.from(new Set(items.map((i) => i.no))).join(", ")} are recorded for each.</div>
      )}
      <div className="space-y-2">
        {checklist.locations.map((loc) => {
          const n = items.filter((i) => done(i, loc)).length;
          const isOpen = expanded === loc;
          return (
            <div key={loc} className="border rounded-md">
              <div className="flex items-center gap-2 px-3 py-2">
                <button className="flex flex-1 items-center gap-2 text-left" onClick={() => setExpanded(isOpen ? null : loc)} data-testid={`button-location-${loc}`}>
                  {isOpen ? <ChevronDown className="w-4 h-4" /> : <ChevronRight className="w-4 h-4" />}
                  <span className="font-mono font-semibold text-sm">{loc}</span>
                  <span className="text-xs text-muted-foreground">{n} / {items.length} answered</span>
                </button>
                <Button size="icon" variant="ghost" className="h-7 w-7" title={`Remove ${loc}`}
                  onClick={() => { if (confirm(`Remove ${loc} and its answers from the checklist?`)) onPatch({ removeLocation: loc }); }}>
                  <X className="w-4 h-4" />
                </Button>
              </div>
              {isOpen && (
                <div className="px-3 pb-3 space-y-2">
                  {items.map((it, idx) => (
                    <div key={it.key}>
                      {/* An item in parts (5a, 5b, 5c) gets its number and title once, above its parts. */}
                      {it.group && items[idx - 1]?.group !== it.group && (
                        <div className="flex items-start gap-2 px-3 pt-2 pb-1" data-testid={`checklist-group-${it.no}`}>
                          <span className="text-xs font-mono text-muted-foreground w-5 pt-0.5">{it.no}</span>
                          <span className="text-sm font-semibold">{it.group}</span>
                        </div>
                      )}
                      <div className={it.group ? "ml-5" : ""}>
                        <ItemRow tpl={tpl} item={it} location={loc} checklist={checklist} defects={defects}
                          projectId={projectId} reportId={reportId} onPatch={onPatch} />
                      </div>
                    </div>
                  ))}
                </div>
              )}
            </div>
          );
        })}
      </div>
    </div>
  );
}

function Seg({ value, options, onChange, testid }: { value: string; options: Array<[string, string, string]>; onChange: (v: string) => void; testid: string }) {
  return (
    <div className="inline-flex rounded-md border overflow-hidden" data-testid={testid}>
      {options.map(([v, label, active]) => (
        <button key={v} type="button" onClick={() => onChange(value === v ? "" : v)}
          className={`px-3 py-1.5 text-xs font-medium border-r last:border-r-0 transition-colors ${value === v ? active : "bg-background hover:bg-accent"}`}>
          {label}
        </button>
      ))}
    </div>
  );
}

function ItemRow({ tpl, item, location, checklist, defects, projectId, reportId, onPatch }: {
  tpl: ChecklistTemplate; item: ChecklistItem; location: string; checklist: Checklist; defects: any[];
  projectId: number; reportId: number; onPatch: (b: any) => void;
}) {
  const { toast } = useToast();
  const key = entryKey(item, location);
  const entry: ChecklistEntry = checklist.entries[key] || emptyEntry();
  const [showCriteria, setShowCriteria] = useState(false);
  const [comment, setComment] = useState(entry.comment);
  const [meas, setMeas] = useState<Record<string, string>>(entry.measurements || {});
  const [why, setWhy] = useState("");
  const [action, setAction] = useState("");
  const [assignedTo, setAssignedTo] = useState("Contractor");
  const [dueDate, setDueDate] = useState("");
  useEffect(() => { setComment(entry.comment); }, [entry.comment]);
  useEffect(() => { setMeas(entry.measurements || {}); }, [JSON.stringify(entry.measurements || {})]);

  const save = (e: Partial<ChecklistEntry>) => onPatch({ entries: { [key]: { ...entry, ...e } } });
  const within = measurementWithin(item, meas);
  const record = useMemo(() => (entry.defectId ? defects.find((d) => d.id === entry.defectId) : null), [entry.defectId, defects]);
  const uid = `${location || tpl.visitLocation}-${itemCode(item)}`;

  const raise = useMutation({
    mutationFn: async () => (await apiRequest("POST", `/api/checklists/${checklist.id}/raise-record`, {
      itemKey: item.key, location, why, action, assignedTo, dueDate,
    })).json(),
    onSuccess: async (r) => {
      queryClient.setQueryData([`/api/reports/${reportId}/checklist`], r.checklist);
      // Give the new record its Action List summary straight away (as the record form does).
      try { await apiRequest("POST", `/api/defects/${r.defect.id}/action-summary/regenerate`, {}); } catch { /* the stale prompt covers it */ }
      queryClient.invalidateQueries({ queryKey: [`/api/reports/${reportId}/action-summaries/stale`] });
      queryClient.invalidateQueries({ queryKey: [`/api/reports/${reportId}/defects`] });
      queryClient.invalidateQueries({ queryKey: [`/api/projects/${projectId}/defects`] });
      toast({ title: `Record ${r.defect.uid} raised`, description: "Open it to add photos." });
      setWhy(""); setAction("");
    },
    onError: (e: any) => toast({ title: "Record not raised", description: e.message, variant: "destructive" }),
  });

  const ns = entry.witnessed === "witnessed" && entry.outcome === "not_satisfactory";
  return (
    <div className={`rounded-md border p-3 ${ns ? "border-red-300 bg-red-50/40" : ""}`} data-testid={`checklist-item-${key}`}>
      <div className="flex items-start gap-2">
        <span className="text-xs font-mono text-muted-foreground w-6 pt-0.5">{itemLabel(item)}</span>
        <div className="flex-1">
          <div className="flex items-center gap-1">
            <span className="text-sm font-medium">{item.title}</span>
            <button type="button" onClick={() => setShowCriteria((v) => !v)} className="text-muted-foreground hover:text-foreground" title="Acceptance criteria (not shown in the report)">
              <Info className="w-3.5 h-3.5" />
            </button>
          </div>
          {showCriteria && (
            <div className="mt-1 text-xs text-muted-foreground bg-muted/50 rounded p-2">
              {item.criteria}{item.specRef ? <span className="block mt-1">Spec ref: {item.specRef}</span> : null}
            </div>
          )}
          <div className="mt-2 flex flex-wrap gap-2">
            <Seg testid={`seg-witnessed-${key}`} value={entry.witnessed}
              options={[["witnessed", "Witnessed", "bg-slate-800 text-white"], ["not_witnessed", "Not witnessed", "bg-slate-400 text-white"]]}
              onChange={(v) => save({ witnessed: v as any, outcome: v === "witnessed" ? entry.outcome : "" })} />
            {entry.witnessed === "witnessed" && (
              <Seg testid={`seg-outcome-${key}`} value={entry.outcome}
                options={[["satisfactory", "Satisfactory", "bg-green-600 text-white"], ["not_satisfactory", "Not satisfactory", "bg-red-600 text-white"]]}
                onChange={(v) => save({ outcome: v as any })} />
            )}
          </div>

          {item.measure && entry.witnessed === "witnessed" && (
            <div className="mt-2 flex flex-wrap items-end gap-3">
              {item.measure.fields.map((f) => (
                <div key={f.key}>
                  <Label className="text-[11px] text-muted-foreground">{f.label} ({f.unit})</Label>
                  <Input inputMode="decimal" className="h-8 w-28" value={meas[f.key] ?? ""}
                    onChange={(e) => setMeas((m) => ({ ...m, [f.key]: e.target.value }))}
                    onBlur={() => { if ((meas[f.key] ?? "") !== (entry.measurements?.[f.key] ?? "")) save({ measurements: meas }); }} />
                </div>
              ))}
              <div className="text-[11px] pb-2">
                <span className="text-muted-foreground">{item.measure.tolerance}</span>
                {within === true && <Badge className="ml-2 bg-green-100 text-green-800 border-green-300" variant="secondary">Within</Badge>}
                {within === false && <Badge className="ml-2 bg-red-100 text-red-800 border-red-300" variant="secondary">Outside tolerance</Badge>}
              </div>
            </div>
          )}

          {entry.witnessed && (
            <div className="mt-2 flex items-start gap-1">
              <Textarea rows={1} className="text-sm min-h-[34px]" placeholder={entry.witnessed === "not_witnessed" ? "Reason (optional), e.g. installation not underway" : "Comment (optional)"}
                value={comment} onChange={(e) => setComment(e.target.value)}
                onBlur={() => { if (comment !== entry.comment) save({ comment }); }} />
              <DictationButton onTranscript={(t) => { const v = comment ? `${comment} ${t}` : t; setComment(v); save({ comment: v }); }} />
            </div>
          )}

          {entry.witnessed && (
            <ItemPhotos checklistId={checklist.id} reportId={reportId} entryKey={key}
              photos={(checklist.photos || []).filter((p) => p.entryKey === key)} required={needsPhoto(entry)} />
          )}

          {ns && (record || entry.defectId ? (
            <div className="mt-2 text-xs flex items-center gap-2">
              <Badge variant="secondary" className="bg-red-100 text-red-800 border-red-300">Record raised</Badge>
              {record ? (
                <Link href={`/projects/${projectId}/reports/${reportId}/defects/${record.id}`}>
                  <span className="font-mono font-semibold underline cursor-pointer inline-flex items-center gap-1">{record.uid} <ExternalLink className="w-3 h-3" /></span>
                </Link>
              ) : <span className="text-muted-foreground">The linked record was deleted.</span>}
              {!record && <Button size="sm" variant="ghost" className="h-6 text-xs" onClick={() => save({ defectId: null })}>Clear link</Button>}
            </div>
          ) : (
            <div className="mt-3 space-y-2 border-t pt-3">
              <div className="text-xs font-semibold">Raise record <span className="font-mono">{uid}</span></div>
              <div>
                <Label className="text-[11px] text-muted-foreground">Why it is not satisfactory</Label>
                <div className="flex items-start gap-1">
                  <Textarea rows={2} value={why} onChange={(e) => setWhy(e.target.value)} className="text-sm" />
                  <DictationButton onTranscript={(t) => setWhy((v) => (v ? `${v} ${t}` : t))} />
                </div>
              </div>
              <div>
                <Label className="text-[11px] text-muted-foreground">What is required</Label>
                <div className="flex items-start gap-1">
                  <Textarea rows={2} value={action} onChange={(e) => setAction(e.target.value)} className="text-sm" />
                  <DictationButton onTranscript={(t) => setAction((v) => (v ? `${v} ${t}` : t))} />
                </div>
              </div>
              <div className="flex flex-wrap items-end gap-3">
                <div>
                  <Label className="text-[11px] text-muted-foreground">By whom</Label>
                  <select className="block h-8 rounded-md border bg-background px-2 text-sm" value={assignedTo} onChange={(e) => setAssignedTo(e.target.value)}>
                    {ROLES.map((r) => <option key={r} value={r}>{r}</option>)}
                  </select>
                </div>
                <div>
                  <Label className="text-[11px] text-muted-foreground">Due (optional)</Label>
                  <Input type="date" className="h-8" value={dueDate} onChange={(e) => setDueDate(e.target.value)} />
                </div>
                <Button size="sm" disabled={!why.trim() || !action.trim() || raise.isPending} onClick={() => raise.mutate()} data-testid={`button-raise-${key}`}>
                  {raise.isPending ? <Loader2 className="w-4 h-4 animate-spin" /> : "Raise record"}
                </Button>
              </div>
            </div>
          ))}
        </div>
      </div>
    </div>
  );
}

// "Add Checklist" button for the inspection's action row (hidden once one is started).
export function StartChecklistButton({ projectId, reportId, project }: { projectId: number; reportId: number; project: any }) {
  const { toast } = useToast();
  const qk = [`/api/reports/${reportId}/checklist`];
  const { data: checklist, isLoading } = useQuery<Checklist | null>({ queryKey: qk });
  const start = useMutation({
    mutationFn: async (templateKey: string) => (await apiRequest("POST", `/api/reports/${reportId}/checklist`, { templateKey })).json(),
    onSuccess: (cl) => {
      queryClient.setQueryData(qk, cl);
      queryClient.invalidateQueries({ queryKey: [`/api/projects/${projectId}`] });
      queryClient.invalidateQueries({ queryKey: ["/api/projects", String(projectId)] });
    },
    onError: (e: any) => toast({ title: "Could not start the checklist", description: e.message, variant: "destructive" }),
  });
  if (isLoading || checklist) return null;
  return (
    <>
      {templatesForProject(project).map((t) => (
        <Button key={t.key} variant="secondary" disabled={start.isPending} onClick={() => start.mutate(t.key)} data-testid={`button-start-checklist-${t.key}`} title={`Add the ${t.name} checklist to this inspection`}>
          <ClipboardCheck className="w-4 h-4 mr-2" /> Add Checklist: {t.name}
        </Button>
      ))}
    </>
  );
}

// Photos for one checklist answer. After each photo is added, asks "Insert another photo?".
function ItemPhotos({ checklistId, reportId, entryKey: key, photos, required }: {
  checklistId: number; reportId: number; entryKey: string; photos: ChecklistPhoto[]; required: boolean;
}) {
  const { toast } = useToast();
  const fileRef = useRef<HTMLInputElement>(null);
  const [uploading, setUploading] = useState(false);
  const [askAnother, setAskAnother] = useState(false);
  const qk = [`/api/reports/${reportId}/checklist`];
  const refresh = () => queryClient.invalidateQueries({ queryKey: qk });

  const onFiles = async (files: FileList | null) => {
    if (!files || files.length === 0) return;
    setUploading(true);
    try {
      for (const file of Array.from(files)) {
        const fd = new FormData();
        fd.append("photo", file);
        fd.append("entryKey", key);
        const res = await fetch(`${API_BASE}/api/checklists/${checklistId}/photos`, { method: "POST", body: fd });
        if (!res.ok) throw new Error((await res.json().catch(() => ({})))?.message || `Upload failed (${res.status})`);
      }
      await refresh();
      setAskAnother(true);
    } catch (e: any) {
      toast({ title: "Photo not added", description: e.message, variant: "destructive" });
    } finally {
      setUploading(false);
      if (fileRef.current) fileRef.current.value = "";
    }
  };
  const remove = async (id: number) => {
    if (!confirm("Delete this photo?")) return;
    await apiRequest("DELETE", `/api/checklist-photos/${id}`);
    refresh();
  };
  const saveCaption = async (id: number, caption: string) => {
    await apiRequest("PATCH", `/api/checklist-photos/${id}`, { caption });
    refresh();
  };

  return (
    <div className="mt-2" data-testid={`photos-${key}`}>
      <input ref={fileRef} type="file" accept="image/*" className="hidden" onChange={(e) => onFiles(e.target.files)} data-testid={`input-photo-${key}`} />
      {photos.length > 0 && (
        <div className="grid grid-cols-3 gap-2 mb-2">
          {photos.map((p, i) => (
            <div key={p.id} className="relative">
              <img src={`${API_BASE}/api/thumbs/${p.filename}`} alt={`Photo ${i + 1}`} className="w-full aspect-[4/3] object-cover rounded border" />
              <button type="button" onClick={() => remove(p.id)} title="Delete photo"
                className="absolute top-1 right-1 rounded-full bg-black/60 text-white p-0.5"><X className="w-3 h-3" /></button>
              <CaptionInput initial={p.caption} placeholder={`Photo ${i + 1} caption (optional)`} onSave={(c) => saveCaption(p.id, c)} />
            </div>
          ))}
        </div>
      )}
      {askAnother ? (
        <div className="flex flex-wrap items-center gap-2 rounded-md border bg-muted/40 px-3 py-2" data-testid={`ask-another-${key}`}>
          <span className="text-sm">Insert another photo?</span>
          <Button size="sm" onClick={() => { setAskAnother(false); fileRef.current?.click(); }} data-testid={`button-another-yes-${key}`}>Yes</Button>
          <Button size="sm" variant="outline" onClick={() => setAskAnother(false)} data-testid={`button-another-no-${key}`}>No</Button>
        </div>
      ) : (
        <div className="flex items-center gap-2">
          <Button size="sm" variant="outline" disabled={uploading} onClick={() => fileRef.current?.click()} data-testid={`button-add-photo-${key}`}>
            {uploading ? <Loader2 className="w-4 h-4 mr-1 animate-spin" /> : <Camera className="w-4 h-4 mr-1" />}
            {photos.length === 0 ? "Add photo" : "Add another photo"}
          </Button>
          {required && photos.length === 0 && (
            <Badge variant="secondary" className="bg-amber-100 text-amber-800 border-amber-300 text-[11px]">Photo required</Badge>
          )}
        </div>
      )}
    </div>
  );
}

function CaptionInput({ initial, placeholder, onSave }: { initial: string; placeholder: string; onSave: (c: string) => void }) {
  const [v, setV] = useState(initial);
  useEffect(() => setV(initial), [initial]);
  return (
    <Input className="mt-1 h-7 text-xs" value={v} placeholder={placeholder} onChange={(e) => setV(e.target.value)}
      onBlur={() => { if (v !== initial) onSave(v); }} />
  );
}
