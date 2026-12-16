import { parseAppendices } from "@shared/appendices";
import { InspectionPeople } from "@/components/inspection-people";
import { useQuery, useMutation } from "@tanstack/react-query";
import { queryClient, apiRequest } from "@/lib/queryClient";
import { Link, useParams, useLocation } from "wouter";
import { Button } from "@/components/ui/button";
import { Card } from "@/components/ui/card";
import {
  Dialog, DialogContent, DialogHeader, DialogTitle,
} from "@/components/ui/dialog";
import { useToast } from "@/hooks/use-toast";
import {
  ArrowLeft, Plus, MapPin, User, UserCheck, ChevronRight, Trash2,
  Settings, X, FileText, Copy, Calendar, Image, Upload
} from "lucide-react";
import { Input } from "@/components/ui/input";
import { Label } from "@/components/ui/label";
import { Checkbox } from "@/components/ui/checkbox";
import type { Project, Report, Defect, Elevation } from "@shared/schema";
import { useState, useMemo } from "react";
import { recordWords } from "@/lib/wording";
import ProjectStatusSection from "@/components/ProjectStatusSection";
import ProjectSetupEditors from "@/components/ProjectSetupEditors";
import { RolesEditor, ScopeOfWorksEditor, BackgroundDocsEditor, AreaRefTemplateEditor, UidFormatEditor, AppendicesEditor } from "@/components/ProjectSetupExtraEditors";

const STANDARD_ELEVATIONS = [
  "North", "North East", "East", "South East",
  "South", "South West", "West", "North West",
];

export default function ProjectDetail() {
  const { id } = useParams<{ id: string }>();
  const [, navigate] = useLocation();
  const { toast } = useToast();
  const [editOpen, setEditOpen] = useState(false);
  const [editForm, setEditForm] = useState<Record<string, string>>({});
  const [editHideLegacyAliases, setEditHideLegacyAliases] = useState(false);
  const [editRecladProject, setEditRecladProject] = useState(false);
  const [customElevation, setCustomElevation] = useState("");
  const [newReportOpen, setNewReportOpen] = useState(false);
  const [newReportForm, setNewReportForm] = useState({
    inspectionNumber: "",
    inspectionDate: new Date().toISOString().split("T")[0],
    revision: "00",
    locationsCovered: "",
    attendees: "[]",
    inspector: "",
  });
  const [elevUploadOpen, setElevUploadOpen] = useState(false);
  const [elevName, setElevName] = useState("");
  const [elevFile, setElevFile] = useState<File | null>(null);
  const [elevUploading, setElevUploading] = useState(false);
  const [startNextOpen, setStartNextOpen] = useState(false);
  const [startNextForm, setStartNextForm] = useState({
    inspectionNumber: "",
    inspectionDate: new Date().toISOString().split("T")[0],
    locationsCovered: "",
    attendees: "[]",
    inspector: "",
  });

  const { data: project, isLoading: projectLoading } = useQuery<Project>({
    queryKey: ["/api/projects", id],
  });

  const { data: reports, isLoading: reportsLoading } = useQuery<Report[]>({
    queryKey: [`/api/projects/${id}/reports`],
  });

  const { data: projectElevations = [], isLoading: elevationsLoading } = useQuery<Elevation[]>({
    queryKey: [`/api/projects/${id}/elevations`],
  });

  const { data: globalSettings } = useQuery<{ workTypes: { code: string; label: string }[] }>({
    queryKey: ["/api/global-settings"],
  });

  const editEnabledParts = useMemo(() => {
    try { return JSON.parse(editForm.enabledUidParts || '{}'); } catch { return { elevation: true, drop: true, level: true, workType: true }; }
  }, [editForm.enabledUidParts]);

  const editSelectedWorkTypes: string[] = useMemo(() => {
    try { return JSON.parse(editForm.primaryWorkTypes || '[]'); } catch { return []; }
  }, [editForm.primaryWorkTypes]);

  const openEditDialog = () => {
    if (!project) return;
    setEditForm({
      name: project.name,
      address: project.address,
      client: project.client,
      afcReference: (project as any).afcReference || "",
      elevations: (project as any).elevations || "[]",
      enabledUidParts: (project as any).enabledUidParts || '{"elevation":true,"drop":true,"level":true,"workType":true}',
      primaryWorkTypes: (project as any).primaryWorkTypes || "[]",
      reportTitle: (project as any).reportTitle || "",
      roles: (project as any).roles || "[]",
      scopeOfWorks: (project as any).scopeOfWorks || "[]",
      backgroundDocs: (project as any).backgroundDocs || "[]",
      areaRefTemplate: (project as any).areaRefTemplate || "",
      uidFormat: (project as any).uidFormat || "",
      appendices: (project as any).appendices ?? JSON.stringify(parseAppendices(null)),
    });
    setEditHideLegacyAliases(Boolean((project as any).hideLegacyAliases));
    setEditRecladProject(Boolean((project as any).recladProject));
    setCustomElevation("");
    setEditOpen(true);
  };

  const toggleEditUidPart = (part: string) => {
    const p = { ...editEnabledParts, [part]: !editEnabledParts[part] };
    setEditForm({ ...editForm, enabledUidParts: JSON.stringify(p) });
  };

  const toggleEditWorkType = (code: string) => {
    const sel = [...editSelectedWorkTypes];
    const idx = sel.indexOf(code);
    if (idx >= 0) sel.splice(idx, 1); else sel.push(code);
    setEditForm({ ...editForm, primaryWorkTypes: JSON.stringify(sel) });
  };

  const updateProjectMutation = useMutation({
    mutationFn: async (data: Record<string, string | boolean>) => {
      const res = await apiRequest("PATCH", `/api/projects/${id}`, { ...data, hideLegacyAliases: editHideLegacyAliases, recladProject: editRecladProject });
      return res.json();
    },
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: ["/api/projects", id] });
      setEditOpen(false);
      toast({ title: "Project updated" });
    },
  });

  const createReportMutation = useMutation({
    mutationFn: async (data: typeof newReportForm) => {
      const res = await apiRequest("POST", `/api/projects/${id}/reports`, data);
      return res.json();
    },
    onSuccess: (data) => {
      queryClient.invalidateQueries({ queryKey: [`/api/projects/${id}/reports`] });
      setNewReportOpen(false);
      setNewReportForm({ inspectionNumber: "", inspectionDate: new Date().toISOString().split("T")[0], revision: "00", locationsCovered: "", attendees: "[]", inspector: "" });
      toast({ title: "Report created" });
      navigate(`/projects/${id}/reports/${data.id}`);
    },
  });

  const startNextInspectionMutation = useMutation({
    mutationFn: async ({ sourceReportId, body }: { sourceReportId: number; body: Record<string, unknown> }) => {
      const res = await apiRequest("POST", `/api/reports/${sourceReportId}/start-next-inspection`, body);
      return res.json();
    },
    onSuccess: (data) => {
      queryClient.invalidateQueries({ queryKey: [`/api/projects/${id}/reports`] });
      setStartNextOpen(false);
      toast({ title: `Inspection ${data.inspectionNumber} started` });
      navigate(`/projects/${id}/reports/${data.id}`);
    },
    onError: (err: any) => {
      toast({ title: "Could not start inspection", description: err?.message || "Please try again", variant: "destructive" });
    },
  });

  const deleteReportMutation = useMutation({
    mutationFn: async (reportId: number) => {
      await apiRequest("DELETE", `/api/reports/${reportId}`);
    },
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: [`/api/projects/${id}/reports`] });
      toast({ title: "Report deleted" });
    },
  });

  const handleElevationUpload = async (e: React.FormEvent) => {
    e.preventDefault();
    if (!elevFile) return;
    setElevUploading(true);
    try {
      const formData = new FormData();
      formData.append("file", elevFile);
      formData.append("name", elevName || elevFile.name);
      const res = await fetch(`/api/projects/${id}/elevations`, {
        method: "POST",
        body: formData,
      });
      if (!res.ok) throw new Error("Upload failed");
      queryClient.invalidateQueries({ queryKey: [`/api/projects/${id}/elevations`] });
      setElevUploadOpen(false);
      setElevName("");
      setElevFile(null);
      toast({ title: "Elevation uploaded" });
    } catch {
      toast({ title: "Upload failed", variant: "destructive" });
    } finally {
      setElevUploading(false);
    }
  };

  const deleteElevationMutation = useMutation({
    mutationFn: async (elevId: number) => {
      await apiRequest("DELETE", `/api/elevations/${elevId}`);
    },
    onSuccess: () => {
      queryClient.invalidateQueries({ queryKey: [`/api/projects/${id}/elevations`] });
      toast({ title: "Elevation deleted" });
    },
  });

  if (projectLoading) {
    return (
      <div className="max-w-3xl mx-auto px-4 py-8">
        <div className="h-8 w-48 bg-muted animate-pulse rounded mb-4" />
        <div className="h-4 w-64 bg-muted animate-pulse rounded mb-8" />
        <div className="space-y-3">
          {[1, 2, 3].map((i) => (
            <div key={i} className="h-20 rounded-lg bg-muted animate-pulse" />
          ))}
        </div>
      </div>
    );
  }

  if (!project) return null;

  const mostRecentReport = reports?.[0];

  const openStartNext = () => {
    if (!mostRecentReport) return;
    const sourceNum = parseInt(String(mostRecentReport.inspectionNumber || "0"), 10);
    const nextNum = Number.isFinite(sourceNum) ? sourceNum + 1 : 1;
    setStartNextForm({
      inspectionNumber: String(nextNum).padStart(2, "0"),
      inspectionDate: new Date().toISOString().split("T")[0],
      locationsCovered: (mostRecentReport as any).locationsCovered || "",
      attendees: (mostRecentReport as any).attendees || "[]",
      inspector: (mostRecentReport as any).inspector || "",
    });
    setStartNextOpen(true);
  };

  return (
    <div className="max-w-3xl mx-auto px-4 py-8">
      {/* Header */}
      <div className="mb-8">
        <Link href="/">
          <button className="flex items-center gap-1.5 text-sm text-muted-foreground hover:text-foreground transition-colors mb-4">
            <ArrowLeft className="w-4 h-4" />
            All Projects
          </button>
        </Link>
        <div className="flex items-start justify-between gap-4">
          <div>
            <h1 className="text-xl font-semibold tracking-tight">
              {project.name}
            </h1>
            <div className="flex flex-wrap gap-x-4 gap-y-1 mt-2 text-sm text-muted-foreground">
              <span className="flex items-center gap-1.5">
                <MapPin className="w-3.5 h-3.5" />
                {project.address}
              </span>
              <span className="flex items-center gap-1.5">
                <User className="w-3.5 h-3.5" />
                {project.client}
              </span>
            </div>
          </div>
          <Button variant="ghost" size="icon" onClick={openEditDialog}>
            <Settings className="w-4 h-4" />
          </Button>
        </div>

        {/* Edit Project Dialog */}
        <Dialog open={editOpen} onOpenChange={setEditOpen}>
          <DialogContent className="max-h-[90vh] overflow-y-auto">
            <DialogHeader>
              <DialogTitle>Edit Project</DialogTitle>
            </DialogHeader>
            <form
              onSubmit={(e) => {
                e.preventDefault();
                updateProjectMutation.mutate(editForm);
              }}
              className="space-y-4 min-w-0"
            >
              {/* Same order as the report title page: address, project, report title. */}
              <div>
                <Label>Site Address</Label>
                <Input value={editForm.address || ""} onChange={(e) => setEditForm({ ...editForm, address: e.target.value })} required />
              </div>
              <div>
                <Label>Project Name</Label>
                <Input value={editForm.name || ""} onChange={(e) => setEditForm({ ...editForm, name: e.target.value })} required />
              </div>
              <div>
                <Label>Report Title</Label>
                <Input
                  value={editForm.reportTitle || ""}
                  onChange={(e) => setEditForm({ ...editForm, reportTitle: e.target.value })}
                  placeholder="e.g. Remedial Works — East Elevation, Stage 2"
                />
                <p className="text-xs text-muted-foreground mt-1">Used on the report title page (full text, no truncation).</p>
              </div>
              <div>
                <Label>Client</Label>
                <Input value={editForm.client || ""} onChange={(e) => setEditForm({ ...editForm, client: e.target.value })} required />
              </div>
              <div>
                <Label>AFC Reference</Label>
                <Input value={editForm.afcReference || ""} onChange={(e) => setEditForm({ ...editForm, afcReference: e.target.value })} />
              </div>
              {/* Elevations picker */}
              <div>
                <Label className="mb-2 block">Elevations</Label>
                <div className="grid grid-cols-2 gap-2">
                  {STANDARD_ELEVATIONS.map((elev) => {
                    const selected: string[] = (() => { try { return JSON.parse(editForm.elevations || "[]"); } catch { return []; } })();
                    return (
                      <label key={elev} className="flex items-center gap-2 text-sm cursor-pointer">
                        <Checkbox
                          checked={selected.includes(elev)}
                          onCheckedChange={(checked) => {
                            const sel: string[] = (() => { try { return JSON.parse(editForm.elevations || "[]"); } catch { return []; } })();
                            if (checked) { sel.push(elev); } else { const idx = sel.indexOf(elev); if (idx !== -1) sel.splice(idx, 1); }
                            setEditForm({ ...editForm, elevations: JSON.stringify(sel) });
                          }}
                        />
                        {elev}
                      </label>
                    );
                  })}
                </div>
                {(() => {
                  const selected: string[] = (() => { try { return JSON.parse(editForm.elevations || "[]"); } catch { return []; } })();
                  const custom = selected.filter((e) => !STANDARD_ELEVATIONS.includes(e));
                  return custom.length > 0 ? (
                    <div className="flex flex-wrap gap-1.5 mt-2">
                      {custom.map((c) => (
                        <span key={c} className="inline-flex items-center gap-1 px-2 py-0.5 bg-accent rounded text-xs">
                          {c}
                          <button type="button" onClick={() => {
                            const sel: string[] = (() => { try { return JSON.parse(editForm.elevations || "[]"); } catch { return []; } })();
                            setEditForm({ ...editForm, elevations: JSON.stringify(sel.filter((e) => e !== c)) });
                          }} className="text-muted-foreground hover:text-destructive"><X className="w-3 h-3" /></button>
                        </span>
                      ))}
                    </div>
                  ) : null;
                })()}
                <div className="flex gap-2 mt-2">
                  <Input
                    placeholder="Add custom elevation..."
                    value={customElevation}
                    onChange={(e) => setCustomElevation(e.target.value)}
                    onKeyDown={(e) => {
                      if (e.key === "Enter" && customElevation.trim()) {
                        e.preventDefault();
                        const sel: string[] = (() => { try { return JSON.parse(editForm.elevations || "[]"); } catch { return []; } })();
                        if (!sel.includes(customElevation.trim())) { sel.push(customElevation.trim()); setEditForm({ ...editForm, elevations: JSON.stringify(sel) }); }
                        setCustomElevation("");
                      }
                    }}
                  />
                  <Button type="button" variant="outline" size="sm" className="shrink-0" onClick={() => {
                    if (customElevation.trim()) {
                      const sel: string[] = (() => { try { return JSON.parse(editForm.elevations || "[]"); } catch { return []; } })();
                      if (!sel.includes(customElevation.trim())) { sel.push(customElevation.trim()); setEditForm({ ...editForm, elevations: JSON.stringify(sel) }); }
                      setCustomElevation("");
                    }
                  }}><Plus className="w-4 h-4" /></Button>
                </div>
              </div>
              {/* UID Parameters */}
              <div>
                <Label className="mb-2 block">UID Parameters</Label>
                <p className="text-xs text-muted-foreground mb-2">Choose which fields appear in the {recordWords(project as any).one} ID</p>
                <div className="space-y-2">
                  <label className="flex items-center gap-2 text-sm cursor-pointer">
                    <Checkbox checked={editEnabledParts.elevation} onCheckedChange={() => toggleEditUidPart("elevation")} />
                    Elevation
                  </label>
                  <label className="flex items-center gap-2 text-sm cursor-pointer">
                    <Checkbox checked={editEnabledParts.drop} onCheckedChange={() => toggleEditUidPart("drop")} />
                    Drop
                  </label>
                  <label className="flex items-center gap-2 text-sm cursor-pointer">
                    <Checkbox checked={true} disabled />
                    Level <span className="text-xs text-muted-foreground">(always on)</span>
                  </label>
                  <label className="flex items-center gap-2 text-sm cursor-pointer">
                    <Checkbox checked={editEnabledParts.workType} onCheckedChange={() => toggleEditUidPart("workType")} />
                    Work Type
                  </label>
                </div>
              </div>

              {/* Work Items */}
              {editEnabledParts.workType && globalSettings && (
                <div>
                  <Label className="mb-2 block">Work Items</Label>
                  <p className="text-xs text-muted-foreground mb-2">Select work types for this project</p>
                  <div className="grid grid-cols-2 gap-1.5 max-h-48 overflow-y-auto">
                    {globalSettings.workTypes.map((wt) => (
                      <label key={wt.code} className="flex items-center gap-2 text-sm cursor-pointer">
                        <Checkbox checked={editSelectedWorkTypes.includes(wt.code)} onCheckedChange={() => toggleEditWorkType(wt.code)} />
                        <span className="font-mono text-xs">{wt.code}</span>
                        <span className="text-xs text-muted-foreground truncate">{wt.label}</span>
                      </label>
                    ))}
                  </div>
                </div>
              )}

              <AreaRefTemplateEditor
                value={editForm.areaRefTemplate || ""}
                onChange={(v) => setEditForm({ ...editForm, areaRefTemplate: v })}
              />

              {Number((project as any)?.featureVersion ?? 1) >= 2 && (
                <UidFormatEditor
                  value={editForm.uidFormat || ""}
                  onChange={(v) => setEditForm({ ...editForm, uidFormat: v })}
                />
              )}
              {Number((project as any)?.featureVersion ?? 1) >= 2 && (
                <AppendicesEditor
                  value={editForm.appendices ?? ""}
                  onChange={(v) => setEditForm({ ...editForm, appendices: v })}
                />
              )}

              <RolesEditor
                value={editForm.roles || "[]"}
                onChange={(v) => setEditForm({ ...editForm, roles: v })}
              />

              <ScopeOfWorksEditor
                value={editForm.scopeOfWorks || "[]"}
                onChange={(v) => setEditForm({ ...editForm, scopeOfWorks: v })}
              />

              <BackgroundDocsEditor
                value={editForm.backgroundDocs || "[]"}
                onChange={(v) => setEditForm({ ...editForm, backgroundDocs: v })}
              />

              {/* Reclad project — offers the Façade reclad – VMU/PMU checklist on its inspections */}
              <div>
                <Label className="mb-2 block">Reclad Project</Label>
                <label className="flex items-center gap-2 text-sm cursor-pointer">
                  <Checkbox
                    checked={editRecladProject}
                    onCheckedChange={(c) => setEditRecladProject(c === true)}
                    data-testid="checkbox-reclad-project"
                  />
                  This is a reclad project
                </label>
                <p className="text-xs text-muted-foreground mt-1">
                  When ticked, inspections on this project can add the Façade reclad – VMU/PMU preparation checklist.
                </p>
              </div>

              {/* SVR Stage 2 — legacy UID alias visibility */}
              <div>
                <Label className="mb-2 block">Legacy UID Aliases</Label>
                <label className="flex items-center gap-2 text-sm cursor-pointer">
                  <Checkbox
                    checked={editHideLegacyAliases}
                    onCheckedChange={(c) => setEditHideLegacyAliases(c === true)}
                  />
                  Hide legacy UID aliases
                </label>
                <p className="text-xs text-muted-foreground mt-1">
                  When off, defect cards show "(prev. &#123;old UID&#125;)" for migrated IDs. Turn on after the next inspection.
                </p>
              </div>

              <Button type="submit" className="w-full" disabled={updateProjectMutation.isPending}>
                {updateProjectMutation.isPending ? "Saving..." : "Save Changes"}
              </Button>

              {/* Categories + Export Profiles editors (saved independently via their own endpoints) */}
              <ProjectSetupEditors projectId={id!} />
            </form>
          </DialogContent>
        </Dialog>

        {/* New Report Dialog */}
        <Dialog open={newReportOpen} onOpenChange={setNewReportOpen}>
          <DialogContent className="max-h-[90vh] overflow-y-auto">
            <DialogHeader>
              <DialogTitle>New Report</DialogTitle>
            </DialogHeader>
            <form
              onSubmit={(e) => {
                e.preventDefault();
                createReportMutation.mutate(newReportForm);
              }}
              className="space-y-4"
            >
              <div className="grid grid-cols-2 gap-3">
                <div>
                  <Label>Inspection Number</Label>
                  <Input value={newReportForm.inspectionNumber} onChange={(e) => setNewReportForm({ ...newReportForm, inspectionNumber: e.target.value })} placeholder="e.g. 01" />
                </div>
                <div>
                  <Label>Revision</Label>
                  <Input value={newReportForm.revision} onChange={(e) => setNewReportForm({ ...newReportForm, revision: e.target.value })} placeholder="00" />
                </div>
              </div>
              <div>
                <Label>Inspection Date</Label>
                <Input type="date" value={newReportForm.inspectionDate} onChange={(e) => setNewReportForm({ ...newReportForm, inspectionDate: e.target.value })} />
              </div>
              <div>
                <Label>Locations Covered</Label>
                <Input value={newReportForm.locationsCovered} onChange={(e) => setNewReportForm({ ...newReportForm, locationsCovered: e.target.value })} placeholder="e.g. North elevation levels 1-5" />
              </div>
              <InspectionPeople
                attendees={newReportForm.attendees}
                inspector={newReportForm.inspector}
                onChange={({ attendees, inspector }) => setNewReportForm({ ...newReportForm, attendees, inspector })}
              />
              <Button type="submit" className="w-full" disabled={createReportMutation.isPending}>
                {createReportMutation.isPending ? "Creating..." : "Create Report"}
              </Button>
            </form>
          </DialogContent>
        </Dialog>
      </div>

      {/* Actions */}
      <div className="flex gap-3 mb-6">
        <Button onClick={() => setNewReportOpen(true)}>
          <Plus className="w-4 h-4 mr-2" />
          New Report
        </Button>
        {mostRecentReport && (
          <Button
            variant="secondary"
            disabled={startNextInspectionMutation.isPending}
            onClick={openStartNext}
          >
            <Copy className="w-4 h-4 mr-2" />
            Start Inspection {(() => {
              const n = parseInt(String(mostRecentReport.inspectionNumber || "0"), 10);
              return String((Number.isFinite(n) ? n : 0) + 1).padStart(2, "0");
            })()}
          </Button>
        )}
      </div>

      {/* Start Next Inspection modal — the ONLY place inspection metadata is set */}
      <Dialog open={startNextOpen} onOpenChange={setStartNextOpen}>
        <DialogContent className="max-h-[90vh] overflow-y-auto">
          <DialogHeader>
            <DialogTitle>Start Next Inspection</DialogTitle>
          </DialogHeader>
          <form
            onSubmit={(e) => {
              e.preventDefault();
              if (!mostRecentReport) return;
              startNextInspectionMutation.mutate({
                sourceReportId: mostRecentReport.id,
                body: {
                  inspectionNumber: startNextForm.inspectionNumber,
                  inspectionDate: startNextForm.inspectionDate,
                  locationsCovered: startNextForm.locationsCovered,
                  attendees: startNextForm.attendees,
                  inspector: startNextForm.inspector,
                },
              });
            }}
            className="space-y-4"
          >
            <div className="grid grid-cols-2 gap-3">
              <div>
                <Label>Inspection Number</Label>
                <Input value={startNextForm.inspectionNumber} onChange={(e) => setStartNextForm({ ...startNextForm, inspectionNumber: e.target.value })} placeholder="e.g. 05" />
              </div>
              <div>
                <Label>Inspection Date</Label>
                <Input type="date" value={startNextForm.inspectionDate} onChange={(e) => setStartNextForm({ ...startNextForm, inspectionDate: e.target.value })} />
              </div>
            </div>
            <div>
              <Label>Locations Covered</Label>
              <Input value={startNextForm.locationsCovered} onChange={(e) => setStartNextForm({ ...startNextForm, locationsCovered: e.target.value })} placeholder="e.g. East Elevation drops 02-06, levels GF-06" />
            </div>
            <InspectionPeople
              attendees={startNextForm.attendees}
              inspector={startNextForm.inspector}
              onChange={({ attendees, inspector }) => setStartNextForm({ ...startNextForm, attendees, inspector })}
            />
            <p className="text-xs text-muted-foreground">
              Carries forward all open and amended records as the base for the new inspection. Closed records stay on the previous report.
            </p>
            <Button type="submit" className="w-full" disabled={startNextInspectionMutation.isPending}>
              {startNextInspectionMutation.isPending ? "Starting..." : "Start Inspection"}
            </Button>
          </form>
        </DialogContent>
      </Dialog>

      {/* Reports List */}
      {reportsLoading ? (
        <div className="space-y-3">
          {[1, 2].map((i) => (
            <div key={i} className="h-20 rounded-lg bg-muted animate-pulse" />
          ))}
        </div>
      ) : !reports?.length ? (
        <div className="flex flex-col items-center justify-center py-16 text-center">
          <FileText className="w-10 h-10 text-muted-foreground/40 mb-4" />
          <h2 className="text-base font-medium mb-1">No reports yet</h2>
          <p className="text-sm text-muted-foreground mb-6 max-w-xs">
            Create your first site visit report to start recording defects and observations.
          </p>
          <Button onClick={() => setNewReportOpen(true)}>
            <Plus className="w-4 h-4 mr-2" />
            New Report
          </Button>
        </div>
      ) : (
        <div className="space-y-3">
          {reports.map((report) => (
            <ReportCard
              key={report.id}
              report={report}
              projectId={id!}
              onDelete={() => {
                if (confirm("Delete this report and all its entries?")) {
                  deleteReportMutation.mutate(report.id);
                }
              }}
            />
          ))}
        </div>
      )}

      {/* Elevations Section */}
      <div className="mt-10">
        <div className="flex items-center justify-between mb-4">
          <h2 className="text-lg font-semibold">Elevations</h2>
          <Button size="sm" onClick={() => setElevUploadOpen(true)}>
            <Upload className="w-4 h-4 mr-2" />
            Upload Elevation
          </Button>
        </div>

        {/* Upload Dialog */}
        <Dialog open={elevUploadOpen} onOpenChange={setElevUploadOpen}>
          <DialogContent>
            <DialogHeader>
              <DialogTitle>Upload Elevation</DialogTitle>
            </DialogHeader>
            <form onSubmit={handleElevationUpload} className="space-y-4">
              <div>
                <Label>Name</Label>
                <Input
                  value={elevName}
                  onChange={(e) => setElevName(e.target.value)}
                  placeholder="e.g. North Elevation"
                />
              </div>
              <div>
                <Label>File (PDF or Image)</Label>
                <Input
                  type="file"
                  accept="image/*,application/pdf"
                  onChange={(e) => setElevFile(e.target.files?.[0] || null)}
                  required
                />
              </div>
              <Button type="submit" className="w-full" disabled={elevUploading || !elevFile}>
                {elevUploading ? "Uploading..." : "Upload"}
              </Button>
            </form>
          </DialogContent>
        </Dialog>

        {elevationsLoading ? (
          <div className="space-y-3">
            {[1, 2].map((i) => (
              <div key={i} className="h-16 rounded-lg bg-muted animate-pulse" />
            ))}
          </div>
        ) : !projectElevations.length ? (
          <div className="flex flex-col items-center justify-center py-10 text-center">
            <Image className="w-10 h-10 text-muted-foreground/40 mb-4" />
            <h3 className="text-base font-medium mb-1">No elevations yet</h3>
            <p className="text-sm text-muted-foreground mb-4 max-w-xs">
              Upload elevation drawings (PDF or image) to annotate with defect markers.
            </p>
            <Button size="sm" onClick={() => setElevUploadOpen(true)}>
              <Upload className="w-4 h-4 mr-2" />
              Upload Elevation
            </Button>
          </div>
        ) : (
          <div className="space-y-3">
            {projectElevations.map((elev) => (
              <Card key={elev.id} className="group relative">
                <Link href={`/projects/${id}/elevations/${elev.id}`}>
                  <div className="flex items-center justify-between p-4 cursor-pointer hover:bg-accent/50 rounded-lg transition-colors">
                    <div className="min-w-0 flex-1">
                      <div className="flex items-center gap-2 mb-1">
                        <Image className="w-4 h-4 text-muted-foreground" />
                        <span className="font-medium">{elev.name}</span>
                        <span className="text-xs text-muted-foreground bg-muted px-1.5 py-0.5 rounded uppercase">
                          {elev.fileType}
                        </span>
                      </div>
                      <p className="text-sm text-muted-foreground">
                        {new Date(elev.createdAt).toLocaleDateString()}
                      </p>
                    </div>
                    <ChevronRight className="w-5 h-5 text-muted-foreground shrink-0 ml-3" />
                  </div>
                </Link>
                <button
                  onClick={(e) => {
                    e.stopPropagation();
                    if (confirm("Delete this elevation and all its markers?")) {
                      deleteElevationMutation.mutate(elev.id);
                    }
                  }}
                  className="absolute top-3 right-12 p-1.5 rounded-md opacity-0 group-hover:opacity-100 hover:bg-destructive/10 hover:text-destructive transition-all"
                >
                  <Trash2 className="w-4 h-4" />
                </button>
              </Card>
            ))}
          </div>
        )}
      </div>

      {/* Project Status (narratives/holds, program, stage map) */}
      <ProjectStatusSection projectId={id!} />
    </div>
  );
}

function ReportCard({ report, projectId, onDelete }: { report: Report; projectId: string; onDelete: () => void }) {
  // Fetch defect count for this report
  const { data: defects } = useQuery<Defect[]>({
    queryKey: [`/api/reports/${report.id}/defects`],
  });

  const entryCount = defects?.length ?? 0;
  const formatDate = (dateStr?: string | null) => {
    if (!dateStr) return "";
    const d = new Date(dateStr);
    return d.toLocaleDateString("en-AU", { day: "2-digit", month: "short", year: "numeric" });
  };

  return (
    <Card className="group relative">
      <Link href={`/projects/${projectId}/reports/${report.id}`}>
        <div className="flex items-center justify-between p-4 cursor-pointer hover:bg-accent/50 rounded-lg transition-colors">
          <div className="min-w-0 flex-1">
            <div className="flex items-center gap-2 mb-1">
              <span className="font-medium">
                {report.inspectionNumber ? `Inspection #${report.inspectionNumber}` : `Report #${report.id}`}
              </span>
              {report.revision && (
                <span className="text-xs text-muted-foreground bg-muted px-1.5 py-0.5 rounded">
                  Rev {report.revision}
                </span>
              )}
            </div>
            <div className="flex flex-wrap gap-x-4 gap-y-1 text-sm text-muted-foreground">
              {report.inspectionDate && (
                <span className="flex items-center gap-1.5">
                  <Calendar className="w-3.5 h-3.5" />
                  {formatDate(report.inspectionDate)}
                </span>
              )}
              {report.locationsCovered && (
                <span className="flex items-center gap-1.5">
                  <MapPin className="w-3.5 h-3.5" />
                  <span className="truncate max-w-[200px]">{report.locationsCovered}</span>
                </span>
              )}
              {(report as any).inspector && (
                <span className="flex items-center gap-1.5">
                  <UserCheck className="w-3.5 h-3.5" />
                  {(report as any).inspector}
                </span>
              )}
              <span>{entryCount} {entryCount === 1 ? "entry" : "entries"}</span>
            </div>
          </div>
          <ChevronRight className="w-5 h-5 text-muted-foreground shrink-0 ml-3" />
        </div>
      </Link>
      <button
        onClick={(e) => {
          e.stopPropagation();
          onDelete();
        }}
        className="absolute top-3 right-12 p-1.5 rounded-md opacity-0 group-hover:opacity-100 hover:bg-destructive/10 hover:text-destructive transition-all"
      >
        <Trash2 className="w-4 h-4" />
      </button>
    </Card>
  );
}
