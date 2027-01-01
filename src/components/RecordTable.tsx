"use client";

import { useEffect, useMemo, useState } from "react";
import { DATA_TABLE_BY_SHEET } from "@/lib/excel/mapping";
import { nextExcelRow, suggestId } from "@/lib/ids";
import type { CellValue } from "@/lib/types";
import { useWorkspace } from "./WorkspaceProvider";

type Lookup = { sheet: string; idHeader: string; nameHeader: string };

const LOOKUPS: Record<string, Lookup> = {
  "Default Supplier ID": { sheet: "Supplier Master", idHeader: "Supplier ID", nameHeader: "Supplier Name" },
  "Supplier ID": { sheet: "Supplier Master", idHeader: "Supplier ID", nameHeader: "Supplier Name" },
  "Tax Treatment ID": { sheet: "Tax Treatment Master", idHeader: "Tax Treatment ID", nameHeader: "Tax Treatment Name" },
  "Default Tax Treatment ID": { sheet: "Tax Treatment Master", idHeader: "Tax Treatment ID", nameHeader: "Tax Treatment Name" },
  "Recipe ID": { sheet: "Recipe Master", idHeader: "Recipe ID", nameHeader: "Recipe Name" },
  "Recipe Version ID": { sheet: "Recipe Version Register", idHeader: "Recipe Version ID", nameHeader: "Recipe Version ID" },
  "Physical Product ID": { sheet: "Physical Product Master", idHeader: "Physical Product ID", nameHeader: "Product Name" },
  "Selling SKU ID": { sheet: "Selling SKU Master", idHeader: "Selling SKU ID", nameHeader: "SKU Name" },
  "Channel ID": { sheet: "Sales Channel Master", idHeader: "Channel ID", nameHeader: "Channel Name" },
  "Customer ID": { sheet: "Customer Master", idHeader: "Customer ID", nameHeader: "Customer Name" },
  "Material ID": { sheet: "Ingredients Master", idHeader: "Material ID", nameHeader: "Material Name" },
  "Supply Pool ID": { sheet: "Supply Pool Master", idHeader: "Supply Pool ID", nameHeader: "Supply Pool Name" },
  "Activity ID": { sheet: "Activity Master", idHeader: "Activity ID", nameHeader: "Activity Name" },
  "Production Session ID": { sheet: "Production Session Master", idHeader: "Production Session ID", nameHeader: "Session Name" },
  "Labour Role ID": { sheet: "Labour Master", idHeader: "Labour Role ID", nameHeader: "Role Name" },
  "Cost Pool ID": { sheet: "Cost Pool Master", idHeader: "Cost Pool ID", nameHeader: "Cost Pool Name" },
  "Packaging Material ID": { sheet: "Ingredients Master", idHeader: "Material ID", nameHeader: "Material Name" },
  "Standard Activity ID": { sheet: "Standard Labour Activities", idHeader: "Standard Activity ID", nameHeader: "Activity Name" },
  "Replaces Cost ID": { sheet: "Operating Cost Master", idHeader: "Operating Cost ID", nameHeader: "Cost Name" },
  "Payment Terms ID": { sheet: "Payment Terms Master", idHeader: "Payment Terms ID", nameHeader: "Terms Name" },
  "Payment Terms Override ID": { sheet: "Payment Terms Master", idHeader: "Payment Terms ID", nameHeader: "Terms Name" },
  "Tax Treatment Override ID": { sheet: "Tax Treatment Master", idHeader: "Tax Treatment ID", nameHeader: "Tax Treatment Name" },
  "Loan ID": { sheet: "Loan Terms", idHeader: "Loan ID", nameHeader: "Lender" },
  "Account ID": { sheet: "Opening Balances", idHeader: "Account ID", nameHeader: "Account Category" },
};

const MULTI_LOOKUPS: Record<string, Lookup[]> = {
  "Input ID": [
    { sheet: "Ingredients Master", idHeader: "Material ID", nameHeader: "Material Name" },
    { sheet: "Recipe Master", idHeader: "Recipe ID", nameHeader: "Recipe Name" },
  ],
  "Target ID": [
    { sheet: "Physical Product Master", idHeader: "Physical Product ID", nameHeader: "Product Name" },
    { sheet: "Selling SKU Master", idHeader: "Selling SKU ID", nameHeader: "SKU Name" },
  ],
};

function display(value: CellValue): string {
  if (value === null || value === undefined) return "";
  return String(value);
}

function parseInput(raw: string, previous: CellValue): CellValue {
  if (raw === "") return null;
  if (typeof previous === "number" || /^-?\d+(\.\d+)?$/.test(raw)) {
    const num = Number(raw);
    if (Number.isFinite(num) && raw.trim() !== "") return num;
  }
  return raw;
}

export function RecordTable({
  sheet,
  title,
  columns,
}: {
  sheet: string;
  title: string;
  columns?: string[];
}) {
  const { workspace, updateRecord, addRecord } = useWorkspace();
  const table = DATA_TABLE_BY_SHEET.get(sheet);
  const [query, setQuery] = useState("");
  const [adding, setAdding] = useState(false);
  const [focusId, setFocusId] = useState("");
  useEffect(() => {
    const record = new URLSearchParams(window.location.search).get("record");
    if (record) {
      setFocusId(record);
      setQuery(record);
    }
  }, []);
  const records = workspace?.model.tables[sheet]?.records ?? [];
  const filtered = useMemo(() => {
    const q = query.trim().toLowerCase();
    if (!q) return records;
    return records.filter((record) =>
      Object.values(record.fields).some((value) => display(value).toLowerCase().includes(q)),
    );
  }, [records, query]);
  if (!workspace || !table) return <div className="empty">Load a workbook to edit {title}.</div>;

  const visible = (columns ?? table.inputColumns).filter((header) => table.inputColumns.includes(header));

  const optionsFor = (header: string) => {
    if (!workspace) return null;
    const lookups = MULTI_LOOKUPS[header] ?? (LOOKUPS[header] ? [LOOKUPS[header]] : null);
    if (!lookups) return null;
    const seen = new Set<string>();
    const options: { id: string; name: string }[] = [];
    for (const lookup of lookups) {
      for (const record of workspace.model.tables[lookup.sheet]?.records ?? []) {
        const id = display(record.fields[lookup.idHeader]);
        if (!id || seen.has(id)) continue;
        seen.add(id);
        options.push({
          id,
          name: display(record.fields[lookup.nameHeader]) || id,
        });
      }
    }
    return options;
  };

  return (
    <section className="card">
      <div className="toolbar">
        <strong>{title}</strong>
        <span className="pill">{records.length} / {table.capacity}</span>
        <input className="search" placeholder="Search" value={query} onChange={(event) => setQuery(event.target.value)} />
        <button className="btn secondary" onClick={() => setAdding((value) => !value)}>Add record</button>
      </div>
      <p className="muted">Blue values are editable inputs. Names are shown for reference; IDs remain the stored keys.</p>
      {adding ? (
        <NewRecordForm
          sheet={sheet}
          headers={visible}
          onCancel={() => setAdding(false)}
          onSave={async (fields) => {
            const row = nextExcelRow(workspace.model, sheet, table.firstDataRow, table.lastDataRow);
            if (row > table.lastDataRow) {
              alert(`Capacity exceeded on ${sheet}: reserved capacity ${table.capacity}.`);
              return;
            }
            await addRecord(sheet, fields, row);
            setAdding(false);
          }}
        />
      ) : null}
      <div style={{ overflowX: "auto" }}>
        <table>
          <thead>
            <tr>
              {visible.map((header) => <th key={header}>{header}</th>)}
            </tr>
          </thead>
          <tbody>
            {filtered.map((record) => (
              <tr key={`${sheet}-${record.excelRow}`} data-record-id={String(record.fields[table.idHeader] ?? "")} className={focusId && Object.values(record.fields).some((value) => String(value ?? "") === focusId) ? "focus-row" : undefined}>
                {visible.map((header) => {
                  const options = optionsFor(header);
                  const value = record.fields[header] ?? null;
                  return (
                    <td key={header} className="input-cell">
                      {options ? (
                        <select
                          value={display(value)}
                          onChange={(event) => updateRecord(sheet, record.excelRow, header, event.target.value || null)}
                        >
                          <option value="">Select…</option>
                          {options.map((option) => (
                            <option key={option.id} value={option.id}>{option.name}</option>
                          ))}
                        </select>
                      ) : (
                        <CellInput
                          value={value}
                          onCommit={(next) => {
                            if (next !== value) void updateRecord(sheet, record.excelRow, header, next);
                          }}
                        />
                      )}
                    </td>
                  );
                })}
              </tr>
            ))}
          </tbody>
        </table>
      </div>
    </section>
  );
}

function CellInput({ value, onCommit }: { value: CellValue; onCommit: (next: CellValue) => void }) {
  const [draft, setDraft] = useState(display(value));
  useEffect(() => { setDraft(display(value)); }, [value]);
  return (
    <input
      type="text"
      value={draft}
      onChange={(event) => setDraft(event.target.value)}
      onBlur={() => onCommit(parseInput(draft, value))}
    />
  );
}

function NewRecordForm({
  sheet,
  headers,
  onCancel,
  onSave,
}: {
  sheet: string;
  headers: string[];
  onCancel: () => void;
  onSave: (fields: Record<string, CellValue>) => Promise<void>;
}) {
  const { workspace } = useWorkspace();
  const table = DATA_TABLE_BY_SHEET.get(sheet)!;
  const initial: Record<string, string> = {};
  for (const header of headers) initial[header] = "";
  if (workspace) initial[table.idHeader] = suggestId(workspace.model, sheet, table.idHeader);
  const [fields, setFields] = useState(initial);

  return (
    <div className="card">
      <div className="form-grid">
        {headers.map((header) => (
          <div className="field" key={header}>
            <label>{header}</label>
            <input value={fields[header] ?? ""} onChange={(event) => setFields({ ...fields, [header]: event.target.value })} />
          </div>
        ))}
      </div>
      <div className="toolbar" style={{ marginTop: 12 }}>
        <button
          className="btn"
          onClick={() => {
            const parsed: Record<string, CellValue> = {};
            for (const header of table.inputColumns) {
              parsed[header] = parseInput(fields[header] ?? "", null);
            }
            void onSave(parsed);
          }}
        >
          Save new record
        </button>
        <button className="btn secondary" onClick={onCancel}>Cancel</button>
      </div>
    </div>
  );
}
