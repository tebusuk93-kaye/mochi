"use client";

import { createContext, useCallback, useContext, useEffect, useMemo, useState, type ReactNode } from "react";
import type { EngineView } from "@/lib/engine";
import type { CellValue, ModelState, WorkspaceView } from "@/lib/types";

type Payload = { workspace: WorkspaceView | null; engine?: EngineView };

type Ctx = {
  loading: boolean;
  error: string | null;
  workspace: WorkspaceView | null;
  engine: EngineView | null;
  refresh: () => Promise<void>;
  loadTemplate: (kind: "demo" | "production") => Promise<void>;
  importFile: (file: File) => Promise<void>;
  saveModel: (model: ModelState) => Promise<void>;
  exportWorkbook: () => Promise<void>;
  updateRecord: (sheet: string, excelRow: number, header: string, value: CellValue) => Promise<void>;
  addRecord: (sheet: string, fields: Record<string, CellValue>, excelRow: number) => Promise<void>;
};

const WorkspaceContext = createContext<Ctx | null>(null);

async function readJson(response: Response) {
  const data = await response.json();
  if (!response.ok) throw new Error(data.error || "Request failed");
  return data as Payload;
}

export function WorkspaceProvider({ children }: { children: ReactNode }) {
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState<string | null>(null);
  const [workspace, setWorkspace] = useState<WorkspaceView | null>(null);
  const [engine, setEngine] = useState<EngineView | null>(null);

  const apply = (payload: Payload) => {
    setWorkspace(payload.workspace);
    setEngine(payload.engine ?? null);
  };

  const refresh = useCallback(async () => {
    setLoading(true);
    try {
      apply(await readJson(await fetch("/api/workspace")));
      setError(null);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Unable to load workspace");
    } finally {
      setLoading(false);
    }
  }, []);

  useEffect(() => {
    void refresh();
  }, [refresh]);

  const loadTemplate = async (kind: "demo" | "production") => {
    setLoading(true);
    try {
      apply(await readJson(await fetch("/api/workspace/load", {
        method: "POST",
        headers: { "content-type": "application/json" },
        body: JSON.stringify({ kind }),
      })));
      setError(null);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Unable to load workbook");
    } finally {
      setLoading(false);
    }
  };

  const importFile = async (file: File) => {
    setLoading(true);
    try {
      const form = new FormData();
      form.set("file", file);
      apply(await readJson(await fetch("/api/workspace/import", { method: "POST", body: form })));
      setError(null);
    } catch (err) {
      setError(err instanceof Error ? err.message : "Import failed");
    } finally {
      setLoading(false);
    }
  };

  const saveModel = async (model: ModelState) => {
    apply(await readJson(await fetch("/api/workspace/model", {
      method: "PUT",
      headers: { "content-type": "application/json" },
      body: JSON.stringify({ model }),
    })));
  };

  const exportWorkbook = async () => {
    const response = await fetch("/api/workspace/export");
    if (!response.ok) {
      const data = await response.json().catch(() => ({ error: "Export failed" }));
      throw new Error(data.error || "Export failed");
    }
    const blob = await response.blob();
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = workspace?.sourceKind?.includes("demo")
      ? "Atelier_Mochi_Financial_Model_V3_DEMO_export.xlsx"
      : "Atelier_Mochi_Financial_Model_V3_Production_export.xlsx";
    link.click();
    URL.revokeObjectURL(url);
  };

  const updateRecord = async (sheet: string, excelRow: number, header: string, value: CellValue) => {
    if (!workspace) return;
    const model = structuredClone(workspace.model);
    const record = model.tables[sheet]?.records.find((item) => item.excelRow === excelRow);
    if (!record) return;
    record.fields[header] = value;
    await saveModel(model);
  };

  const addRecord = async (sheet: string, fields: Record<string, CellValue>, excelRow: number) => {
    if (!workspace) return;
    const model = structuredClone(workspace.model);
    model.tables[sheet].records.push({ excelRow, fields });
    await saveModel(model);
  };

  const value = useMemo<Ctx>(() => ({
    loading, error, workspace, engine, refresh, loadTemplate, importFile, saveModel, exportWorkbook, updateRecord, addRecord,
  }), [loading, error, workspace, engine, refresh]);

  return <WorkspaceContext.Provider value={value}>{children}</WorkspaceContext.Provider>;
}

export function useWorkspace() {
  const ctx = useContext(WorkspaceContext);
  if (!ctx) throw new Error("WorkspaceProvider missing");
  return ctx;
}
