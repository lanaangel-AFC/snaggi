import { Switch, Route, Router } from "wouter";
import { useHashLocation } from "wouter/use-hash-location";
import { AuthGate } from "@/components/AuthGate";
import UsersPage from "@/pages/users";
import { queryClient } from "./lib/queryClient";
import { QueryClientProvider } from "@tanstack/react-query";
import { Toaster } from "@/components/ui/toaster";
import { TooltipProvider } from "@/components/ui/tooltip";
import NotFound from "@/pages/not-found";
import ProjectList from "@/pages/project-list";
import ProjectDetail from "@/pages/project-detail";
import ReportDetail from "@/pages/report-detail";
import InspectionTodos from "@/pages/inspection-todos";
import DefectForm from "@/pages/defect-form";
import InstructionForm from "@/pages/instruction-form";
import AnnotationCanvas from "@/pages/annotation-canvas";
import SharedReport from "@/pages/shared-report";
import MigrationPreview from "@/pages/migration-preview";
import { PerplexityAttribution } from "@/components/PerplexityAttribution";

function AppRouter() {
  return (
    <Switch>
      <Route path="/" component={ProjectList} />
      <Route path="/projects/:id" component={ProjectDetail} />
      <Route path="/projects/:projectId/reports/:reportId" component={ReportDetail} />
      <Route path="/projects/:projectId/reports/:reportId/todos" component={InspectionTodos} />
      <Route path="/projects/:projectId/reports/:reportId/defects/new-defect" component={DefectForm} />
      <Route path="/projects/:projectId/reports/:reportId/defects/new-observation" component={DefectForm} />
      <Route path="/projects/:projectId/reports/:reportId/defects/:defectId" component={DefectForm} />
      <Route path="/projects/:projectId/reports/:reportId/instructions/:instructionId" component={InstructionForm} />
      {/* Report-scoped canvas: the drawing-first entry point. The unscoped route below is
          kept for older links and falls back to the project's newest inspection. */}
      <Route path="/projects/:projectId/reports/:reportId/elevations/:elevationId" component={AnnotationCanvas} />
      <Route path="/projects/:projectId/elevations/:elevationId" component={AnnotationCanvas} />
      <Route path="/admin/migration-preview/:projectId" component={MigrationPreview} />
      <Route path="/admin/migration-preview" component={MigrationPreview} />
      <Route path="/share/:token" component={SharedReport} />
      <Route path="/users" component={UsersPage} />
      <Route component={NotFound} />
    </Switch>
  );
}

function App() {
  return (
    <QueryClientProvider client={queryClient}>
      <TooltipProvider>
        <Toaster />
        <Router hook={useHashLocation}>
          <div className="min-h-screen flex flex-col">
            {/* Client share links open without signing in. */}
            <AuthGate bypass={typeof window !== "undefined" && window.location.hash.startsWith("#/share/")}>
              <main className="flex-1">
                <AppRouter />
              </main>
            </AuthGate>
            <footer className="py-3 px-4 text-center border-t">
              <PerplexityAttribution />
            </footer>
          </div>
        </Router>
      </TooltipProvider>
    </QueryClientProvider>
  );
}

export default App;
