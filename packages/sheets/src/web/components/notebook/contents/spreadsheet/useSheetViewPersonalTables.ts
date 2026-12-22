"use client";











/*!
 * MR Office - https://mroffice.ai
 * Copyright (C) 2026 MRNote. SPDX-License-Identifier: AGPL-3.0-only
 * Licensed under the GNU AGPL v3 with the additional terms in NOTICE.md.
 */
import { useEffect, useRef } from "react";
import { gridPersonalKey, loadPersonal, watchPersonal, writePersonal, type PersonalGridTable } from "@mrnote/core/web/lib/databases/personal-view.ts";
import { sheetViewAuthoringBlocker, sheetViewStateOfSheet, type SpreadsheetSheetViewTableState } from "../../../../lib/spreadsheet/sheet-views";
import { type SheetModel } from "./spreadsheetSheetModel";
import { type SheetViewSession } from "./spreadsheetSheetViews";

export interface SheetViewPersonalTablesInputs {
   
  pageId: string | null;
  sheet: SheetModel;
  sheetViewSession: SheetViewSession | null;
  /** Opens a temporary Sheet View of the current sheet holding these tables' criteria; false when it could not. */
  restoreTemporarySheetView: (tables: SpreadsheetSheetViewTableState[]) => boolean;
}

/** One table's criteria as the grid's personal row holds them (null: none). */
export function personalGridOf(state: SpreadsheetSheetViewTableState | undefined): PersonalGridTable | null {
  if (!state) return null;
  const out: PersonalGridTable = {};
  if (state.columnFilters && Object.keys(state.columnFilters).length > 0) out.columnFilters = state.columnFilters;
  if (state.sortState && state.sortState.conditions.length > 0) out.sortState = state.sortState;
  return out.columnFilters || out.sortState ? out : null;
}

/** The kept criteria still meaningful for the table as it is now (its columns by id). */
export function personalGridForTable(grid: PersonalGridTable, columns: ReadonlyArray<{ id: number }>): SpreadsheetSheetViewTableState | null {
  const ids = new Set(columns.map((column) => String(column.id)));
  const columnFilters = Object.fromEntries(Object.entries(grid.columnFilters ?? {}).filter(([id]) => ids.has(id)));
  const conditions = (grid.sortState?.conditions ?? []).filter((condition) => ids.has(String(condition.columnId)));
  if (Object.keys(columnFilters).length === 0 && conditions.length === 0) return null;
  return { tableId: "", ...(Object.keys(columnFilters).length > 0 ? { columnFilters } : {}), ...(conditions.length > 0 ? { sortState: { conditions } } : {}) };
}

export function useSheetViewPersonalTables({ pageId, sheet, sheetViewSession, restoreTemporarySheetView }: SheetViewPersonalTablesInputs): void {
  const written = useRef(new Map<string, string>());
  const wasTemporary = useRef<{ sheetId: string; tableIds: string[] } | null>(null);
  const restoreRef = useRef(restoreTemporarySheetView);
  restoreRef.current = restoreTemporarySheetView;
  const sessionRef = useRef(sheetViewSession);
  sessionRef.current = sheetViewSession;
  const sheetRef = useRef(sheet);
  sheetRef.current = sheet;

  const keep = (tableId: string, grid: PersonalGridTable | null) => {
    if (!pageId) return;
    const key = gridPersonalKey(pageId, tableId);
    const text = JSON.stringify(grid);
    if (written.current.get(key) === text) return;
    written.current.set(key, text);
    writePersonal(key, grid ? { grid } : null);
  };

  // The temporary view's criteria, kept as they change; Default or a name ends it (Excel discards / the file keeps it).
  useEffect(() => {
    if (!pageId) return;
    const temporary = sheetViewSession?.sheetId === sheet.id && sheetViewSession.activeViewId === "temporary";
    if (temporary) {
      const state = sheetViewStateOfSheet(sheet, sheetViewSession);
      const tableIds = (sheet.dataTables ?? []).map((table) => table.id);
      for (const tableId of tableIds) keep(tableId, personalGridOf(state.tables?.find((entry) => entry.tableId === tableId)));
      wasTemporary.current = { sheetId: sheet.id, tableIds };
      return;
    }
    const was = wasTemporary.current;
    if (was && was.sheetId === sheet.id) {
      wasTemporary.current = null;
      for (const tableId of was.tableIds) keep(tableId, null);
    } else if (was && was.sheetId !== sheet.id) {
      wasTemporary.current = null; // another sheet shown: its temporary view stays kept for the next visit
    }
  }, [pageId, sheet, sheetViewSession]); // eslint-disable-line react-hooks/exhaustive-deps

  // A sheet shown with no Sheet View open: the person's kept temporary view of its tables opens again.
  const asked = useRef(new Set<string>());
  useEffect(() => {
    if (!pageId) return;
    const sheetId = sheet.id;
    const tables = (sheet.dataTables ?? []).filter((table) => table.id);
    if (tables.length === 0 || asked.current.has(sheetId)) return;
    asked.current.add(sheetId);
    let live = true;
    let answered = false;
    void Promise.all(tables.map((table) => loadPersonal(gridPersonalKey(pageId, table.id)).then((changes) => ({ table, grid: changes?.grid ?? null }))))
      .then((answers) => {
        if (!live) return;
        answered = true;
        const now = sheetRef.current;
        if (now.id !== sheetId || sessionRef.current?.sheetId === sheetId || sheetViewAuthoringBlocker(now)) return;
        const restore = answers.flatMap(({ table, grid }) => {
          const current = (now.dataTables ?? []).find((candidate) => candidate.id === table.id);
          const state = grid && current ? personalGridForTable(grid, current.columns ?? []) : null;
          return state ? [{ ...state, tableId: table.id }] : [];
        });
        if (restore.length === 0) return;
        for (const state of restore) written.current.set(gridPersonalKey(pageId, state.tableId), JSON.stringify(personalGridOf(state)));
        restoreRef.current(restore);
      });
    return () => { live = false; if (!answered) asked.current.delete(sheetId); };
  }, [pageId, sheet.id]); // eslint-disable-line react-hooks/exhaustive-deps

  // The table's plain database view set this person's "just for me" (one row for both, personal-grid.ts): with no
  // Sheet View open on the sheet, the grid opens the temporary view holding it, as it does on a visit.
  const tableKeys = (sheet.dataTables ?? []).map((table) => table.id).filter(Boolean).join("\n");
  useEffect(() => {
    if (!pageId || !tableKeys) return;
    const stops = tableKeys.split("\n").map((tableId) => {
      const key = gridPersonalKey(pageId, tableId);
      return watchPersonal(key, (changes) => {
        if (written.current.get(key) === JSON.stringify(changes?.grid ?? null)) return; // the grid's own write
        const now = sheetRef.current;
        const current = (now.dataTables ?? []).find((candidate) => candidate.id === tableId);
        const state = changes?.grid && current ? personalGridForTable(changes.grid, current.columns ?? []) : null;
        if (!state) return;
        written.current.set(key, JSON.stringify(personalGridOf(state)));
        if (sessionRef.current?.sheetId === now.id || sheetViewAuthoringBlocker(now)) return;
        queueMicrotask(() => { restoreRef.current([{ ...state, tableId }]); });
      });
    });
    return () => stops.forEach((stop) => stop());
  }, [pageId, sheet.id, tableKeys]);
}
