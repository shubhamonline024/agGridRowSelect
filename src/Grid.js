import React, { useState, useRef, useMemo, useCallback } from "react";
import { AgGridReact } from "ag-grid-react";
import { ModuleRegistry, AllCommunityModule } from "ag-grid-community";
import "ag-grid-community/styles/ag-grid.css";
import "ag-grid-community/styles/ag-theme-alpine.css";

ModuleRegistry.registerModules([AllCommunityModule]);

const Grid = () => {
  const gridRef = useRef();

  // Mock data
  const [rowData] = useState([
    { make: "Toyota", model: "Celica", price: 35000 },
    { make: "Ford", model: "Mondeo", price: 32000 },
    { make: "Porsche", model: "Boxster", price: 72000 },
    { make: "BMW", model: "M3", price: 65000 },
    { make: "Audi", model: "Q7", price: 55000 },
    { make: "Mercedes", model: "C63", price: 68000 },
    { make: "Tesla", model: "Model S", price: 80000 },
    { make: "Volvo", model: "XC90", price: 58000 },
    { make: "Jaguar", model: "F-Type", price: 75000 },
    { make: "Honda", model: "Civic", price: 25000 },
    { make: "Volkswagen", model: "Golf", price: 28000 },
    { make: "Kia", model: "Sportage", price: 30000 },
    { make: "Hyundai", model: "Tucson", price: 29000 },
    { make: "Mazda", model: "CX-5", price: 31000 },
    { make: "Nissan", model: "Qashqai", price: 27000 },
  ]);

  const [columnDefs] = useState([
    { field: "make" },
    { field: "model" },
    { field: "price" },
  ]);

  // Track the 'anchor' row index - the start of a range selection
  const anchorIndexRef = useRef(null);

  const onCellFocused = useCallback((params) => {
    // If user just moves focus without shift, update anchor
    // Note: we can't easily detect "Shift is pressed" inside onCellFocused purely from params
    // but usually if we are driving this via keyboard event, we handle it there.
    // However, for mouse clicks, we rely on AG Grid's native selection.

    // IMPORTANT: We only update anchor here if we assume this is a new "start" of selection
    // which usually happens on simple Click or simple Arrow move.
    // But onCellFocus happens *during* Shift navigation too.

    // A better strategy might be to handle Anchor updates in CellClicked or logic
    // matching purely keyboard flow.

    if (params.rowIndex !== null) {
      // We might simply update a ref to know "current focus"
      // anchor is usually set explicitly when a new single selection is made.
    }
  }, []);

  const onCellKeyDown = useCallback((params) => {
    const { event, rowIndex, api } = params;

    if (!event) return;

    const isShift = event.shiftKey;
    const isCtrl = event.ctrlKey || event.metaKey;
    const key = event.key;

    if ((key === "ArrowUp" || key === "ArrowDown") && isShift) {
      // Prevent default grid navigation if we want to fully control,
      // OR let it move focus, then we sync selection.
      // AG Grid default behavior with Shift+Arrow might be "Range Selection" (Cells) which we might explicitly not want if we want Row Selection.

      // If we want to emulate Excel ROW selection:

      // 1. Establish Anchor if not set
      if (anchorIndexRef.current === null) {
        anchorIndexRef.current = rowIndex;
      }

      // 2. Calculate new target
      let targetIndex = rowIndex;
      if (key === "ArrowUp") {
        targetIndex = Math.max(0, rowIndex - 1);
      } else {
        targetIndex = Math.min(api.getDisplayedRowCount() - 1, rowIndex + 1);
      }

      // We explicitly select the range from Anchor to Target
      const start = Math.min(anchorIndexRef.current, targetIndex);
      const end = Math.max(anchorIndexRef.current, targetIndex);

      // Select range
      // If CTRL is NOT pressed, we might want to clear other selections?
      // Excel: Shift+Arrow extends current selection block. It usually keeps previous disjoint selections if you started a NEW block?
      // Actually Excel:
      // Click A. Shift+ArrowDown -> A, B.
      // Ctrl+Click D. (A, B, D selected). Shift+ArrowDown -> (A, B, D, E). (D is anchor).

      // Ag-Grid "deselectAll" clears everything.
      // We probably want to keep "others" if Ctrl was detected previously,
      // but typically Shift+Arrow is a "range extension".
      // Simple approach: Clear everything, select range. (Matches simple Excel use case).
      // Handling complex multi-range + shift extension is complex.
      // Let's stick to: Clear All, Select Range defined by Anchor <-> Focused.

      // Wait, if we use `api.forEachNode`, we can set selection.

      // Optimization: Just update.
      // But we need to move focus too!
      // We let the default event propagation happen so AG Grid moves the focus?
      // If we let AG grid move focus, `params.rowIndex` is the *old* one.

      // Let's manually move focus to ensure sync.
      api.setFocusedCell(targetIndex, params.column.colId);

      // Select Range
      api.forEachNode((node) => {
        const idx = node.rowIndex;
        if (idx >= start && idx <= end) {
          node.setSelected(true);
        } else {
          // If we assume "Shift" implies "Extend from anchor *exclusively*", we might clear others.
          // However, preserving existing selections (like Ctrl+Select elsewhere) is nicer.
          // For this request, let's just ensure the range is selected.

          // If we want strict Excel behavior for a *single* block:
          // usually we clear outside the block *if* it's a fresh range.
          // But let's just Select the new set.
          // To support "growing" and "shrinking", we need to know what to *deselect* if the user backs up.
          // e.g. Anchor=0. Focus=5. Select 0-5.
          // User presses ArrowUp. Focus=4. Select 0-4. Node 5 should be Deselected?
          // YES. This implies we should Clear Selection and re-select Range 0-4?
          // Or smarter: explicitly matching the range.

          // Strategy: Clear All (or all in "current contiguous block"?)
          // Simple Strategy: Clear All, Select Range. (Lossy for disjoint selections but robust for single range).
          if (!isCtrl) {
            node.setSelected(false);
          }
        }
      });

      // Re-select range to be sure (since we might have cleared it)
      for (let i = start; i <= end; i++) {
        const node = api.getDisplayedRowAtIndex(i);
        if (node) node.setSelected(true);
      }

      // Prevent default to avoid double-handling
      // event.preventDefault();
      // Actually, we want custom focus movement so we handled it.
    } else if (
      (key === "ArrowUp" || key === "ArrowDown") &&
      !isShift &&
      !isCtrl
    ) {
      // Normal navigation: update anchor
      // We can do this in onCellFocused, but doing it here ensures we capture the intent "User moved"
      // But `rowIndex` is current. Target is next.
      // We'll let default happen, but verify Anchor updates in `onCellFocused` or `onCellClicked`.
    }
  }, []);

  // Update anchor on Click
  const onCellClicked = useCallback((params) => {
    if (params.rowIndex !== null) {
      anchorIndexRef.current = params.rowIndex;
    }
  }, []);

  // also need to handle "Normal Arrow Move" updating the anchor
  // If we just listen to focus change:
  const handleCellFocused = useCallback((params) => {
    // If no shift key is pressed (we can't check explicitly here easily without window listener or sophisticated tracking),
    // we assume if the navigation happened, it resets anchor UNLESS we are in a text selection mode.
    // But checking Shift status is hard in `onCellFocused`.
    // Easier: Use `onBodyScroll` or passivity? No.
    // Alternative: Use a global key listener or just rely on 'onCellKeyDown' (which catches arrows) + 'onCellClicked'.
    // If user navigates with Arrows, 'onCellKeyDown' fires for Arrow.
    // We can update anchor there for non-shift arrows.
  }, []);

  const handleKeyDown = useCallback((params) => {
    const { event, rowIndex, api } = params;
    if (!event) return;
    const key = event.key;

    // Update anchor on simple arrow move
    if ((key === "ArrowUp" || key === "ArrowDown") && !event.shiftKey) {
      // We anticipate the move.
      // Future index:
      let nextIndex = rowIndex;
      if (key === "ArrowUp") nextIndex = Math.max(0, rowIndex - 1);
      else nextIndex = Math.min(api.getDisplayedRowCount() - 1, rowIndex + 1);

      anchorIndexRef.current = nextIndex;

      // Optionally select the row if we want "Arrow moves selection"
      const node = api.getDisplayedRowAtIndex(nextIndex);
      if (node) {
        node.setSelected(true, true); // true = clearSelection (allow multiple true? No, usually Arrow moves single selection, so clear others)
        // The second arg 'clearSelection' -> true clears others.
      }
    }

    // Now the Shift Logic from before
    if ((key === "ArrowUp" || key === "ArrowDown") && event.shiftKey) {
      // ... implementation

      if (anchorIndexRef.current === null) anchorIndexRef.current = rowIndex;

      let targetIndex = rowIndex;
      if (key === "ArrowUp") targetIndex = Math.max(0, rowIndex - 1);
      else targetIndex = Math.min(api.getDisplayedRowCount() - 1, rowIndex + 1);

      const start = Math.min(anchorIndexRef.current, targetIndex);
      const end = Math.max(anchorIndexRef.current, targetIndex);

      // Clear and Select Range
      api.forEachNode((node) => {
        const idx = node.rowIndex;
        if (idx >= start && idx <= end) {
          node.setSelected(true);
        } else {
          if (!event.ctrlKey) node.setSelected(false);
        }
      });

      // Move focus manually
      api.setFocusedCell(targetIndex, params.column.colId);

      // Prevent default so we don't fight AG Grid
      // Note: If we prevent default, `onCellFocused` might not fire, which is good as we handled it.
      // event.preventDefault() isn't directly on `params.event` in React synthetic?
      // AG Grid event is native DOM event wrapped?
      // params.event is the browser event.
      // But `onCellKeyDown` is passive?
      // Usually we can just rely on `suppressKeyboardEvent` callback if we want to BLOCK grid nav.
      // But `onCellKeyDown` is just a listener.

      // For custom navigation override, `suppressKeyboardEvent` is better, but `onCellKeyDown` works if we don't mind double-events or if we are careful.
      // Actually, if we use `api.setFocusedCell`, we override.
    }
  }, []);

  return (
    <div
      className="ag-theme-alpine"
      style={{ height: 400, width: 600, margin: "20px auto" }}
    >
      <AgGridReact
        rowData={rowData}
        columnDefs={columnDefs}
        rowSelection="multiple"
        suppressRowClickSelection={false}
        onCellClicked={onCellClicked}
        onCellKeyDown={handleKeyDown}
        // We use processCellForClipboard via defaults...
      />
    </div>
  );
};

export default Grid;
