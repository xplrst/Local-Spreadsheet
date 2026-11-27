import { forwardRef, useEffect, useImperativeHandle, useRef } from 'react';
import type { IDisposable, IWorkbookData, Univer } from '@univerjs/core';
import { createUniver, LocaleType } from '@univerjs/presets';

// Preset modules
import { UniverSheetsCorePreset } from '@univerjs/presets/preset-sheets-core';
import { UniverSheetsConditionalFormattingPreset } from '@univerjs/presets/preset-sheets-conditional-formatting';
import { UniverSheetsDataValidationPreset } from '@univerjs/presets/preset-sheets-data-validation';
import { UniverSheetsFilterPreset } from '@univerjs/presets/preset-sheets-filter';
import { UniverSheetsFindReplacePreset } from '@univerjs/presets/preset-sheets-find-replace';
import { UniverSheetsHyperLinkPreset } from '@univerjs/presets/preset-sheets-hyper-link';
import { UniverSheetsNotePreset } from '@univerjs/presets/preset-sheets-note';
import { UniverSheetsSortPreset } from '@univerjs/presets/preset-sheets-sort';
import { UniverSheetsTablePreset } from '@univerjs/presets/preset-sheets-table';
import { UniverSheetsThreadCommentPreset } from '@univerjs/presets/preset-sheets-thread-comment';
import { UniverSheetsDrawingPreset } from '@univerjs/presets/preset-sheets-drawing';

// Styles
import '@univerjs/presets/lib/styles/preset-sheets-core.css';
import '@univerjs/presets/lib/styles/preset-sheets-conditional-formatting.css';
import '@univerjs/presets/lib/styles/preset-sheets-data-validation.css';
import '@univerjs/presets/lib/styles/preset-sheets-filter.css';
import '@univerjs/presets/lib/styles/preset-sheets-find-replace.css';
import '@univerjs/presets/lib/styles/preset-sheets-hyper-link.css';
import '@univerjs/presets/lib/styles/preset-sheets-note.css';
import '@univerjs/presets/lib/styles/preset-sheets-sort.css';
import '@univerjs/presets/lib/styles/preset-sheets-table.css';
import '@univerjs/presets/lib/styles/preset-sheets-thread-comment.css';
import '@univerjs/presets/lib/styles/preset-sheets-drawing.css';

// Locales
import coreEnUS from '@univerjs/presets/preset-sheets-core/locales/en-US';
import condFormatEnUS from '@univerjs/presets/preset-sheets-conditional-formatting/locales/en-US';
import dataValidEnUS from '@univerjs/presets/preset-sheets-data-validation/locales/en-US';
import filterEnUS from '@univerjs/presets/preset-sheets-filter/locales/en-US';
import findReplaceEnUS from '@univerjs/presets/preset-sheets-find-replace/locales/en-US';
import hyperLinkEnUS from '@univerjs/presets/preset-sheets-hyper-link/locales/en-US';
import noteEnUS from '@univerjs/presets/preset-sheets-note/locales/en-US';
import sortEnUS from '@univerjs/presets/preset-sheets-sort/locales/en-US';
import tableEnUS from '@univerjs/presets/preset-sheets-table/locales/en-US';
import threadCommentEnUS from '@univerjs/presets/preset-sheets-thread-comment/locales/en-US';
import drawingEnUS from '@univerjs/presets/preset-sheets-drawing/locales/en-US';

const enUS = {
  ...coreEnUS,
  ...condFormatEnUS,
  ...dataValidEnUS,
  ...filterEnUS,
  ...findReplaceEnUS,
  ...hyperLinkEnUS,
  ...noteEnUS,
  ...sortEnUS,
  ...tableEnUS,
  ...threadCommentEnUS,
  ...drawingEnUS,
};

type UniverWorkbookInstance = ReturnType<
  ReturnType<typeof createUniver>['univerAPI']['createUniverSheet']
>;

export interface UniverSheetHandle {
  getSnapshot: () => Partial<IWorkbookData> | null;
  getActiveSheetId: () => string | undefined;
}

interface UniverSheetProps {
  id: string;
  name: string;
  snapshot: Partial<IWorkbookData> | null;
  onSave: (snapshot: Partial<IWorkbookData>) => void;
}

export const UniverSheet = forwardRef<UniverSheetHandle, UniverSheetProps>(function UniverSheet(
  { id, name, snapshot, onSave },
  ref
) {
  const containerRef = useRef<HTMLDivElement>(null);
  const univerRef = useRef<Univer | null>(null);
  const workbookRef = useRef<UniverWorkbookInstance | null>(null);
  const isInitializedRef = useRef<boolean>(false);
  const onSaveRef = useRef(onSave);
  onSaveRef.current = onSave;

  useImperativeHandle(ref, () => ({
    getSnapshot: () => {
      try {
        return workbookRef.current ? workbookRef.current.save() : null;
      } catch (err) {
        console.error("Failed to read workbook snapshot:", err);
        return null;
      }
    },
    getActiveSheetId: () => {
      try {
        return workbookRef.current?.getActiveSheet()?.getSheetId();
      } catch {
        return undefined;
      }
    },
  }));

  useEffect(() => {
    if (!containerRef.current) return;

    let isEffectActive = true;
    let initTimer: ReturnType<typeof setTimeout> | null = null;
    let saveTimer: ReturnType<typeof setTimeout> | null = null;
    let disposable: IDisposable | null = null;
    let univerInstance: Univer | null = null;

    isInitializedRef.current = false;

    const runInit = () => {
      if (!isEffectActive || !containerRef.current) return;

      if (univerRef.current) {
        try {
          univerRef.current.dispose();
        } catch (e) {
          console.error("Error disposing old Univer instance:", e);
        }
        univerRef.current = null;
        workbookRef.current = null;
      }

      containerRef.current.replaceChildren();

      try {
        const { univer, univerAPI } = createUniver({
          locale: LocaleType.EN_US,
          locales: {
            [LocaleType.EN_US]: enUS,
          },
          presets: [
            UniverSheetsCorePreset({
              container: containerRef.current,
              header: true,
              toolbar: true,
              contextMenu: true,
            }),
            UniverSheetsConditionalFormattingPreset(),
            UniverSheetsDataValidationPreset(),
            UniverSheetsFilterPreset(),
            UniverSheetsFindReplacePreset(),
            UniverSheetsHyperLinkPreset(),
            UniverSheetsNotePreset(),
            UniverSheetsSortPreset(),
            UniverSheetsTablePreset(),
            UniverSheetsThreadCommentPreset(),
            UniverSheetsDrawingPreset(),
          ],
        });

        if (!isEffectActive) {
          try {
            univer.dispose();
          } catch {
            // Ignore disposal error during teardown
          }
          return;
        }

        univerRef.current = univer;
        univerInstance = univer;

        const workbookData: Partial<IWorkbookData> = snapshot || {
          id: id,
          name: name || "Untitled Sheet",
          sheetOrder: ["sheet-01"],
          sheets: {
            "sheet-01": {
              id: "sheet-01",
              name: "Sheet 1",
              rowCount: 100,
              columnCount: 26
            }
          }
        };

        const workbook = univerAPI.createUniverSheet(workbookData);
        workbookRef.current = workbook;

        // Debounce user command autosaves to avoid spamming backend during bulk edits
        disposable = workbook.onCommandExecuted(() => {
          if (!isInitializedRef.current) return;
          if (saveTimer) clearTimeout(saveTimer);
          saveTimer = setTimeout(() => {
            if (!isEffectActive || !workbookRef.current) return;
            try {
              const currentSnapshot = workbookRef.current.save();
              onSaveRef.current(currentSnapshot);
            } catch (err) {
              console.error("Error generating snapshot on change:", err);
            }
          }, 600);
        });

        initTimer = setTimeout(() => {
          if (isEffectActive) {
            isInitializedRef.current = true;
          }
        }, 800);

      } catch (error) {
        console.error("Failed to initialize Univer workspace:", error);
      }
    };

    const deferTimer = setTimeout(runInit, 0);

    return () => {
      isEffectActive = false;
      clearTimeout(deferTimer);
      if (initTimer) clearTimeout(initTimer);
      if (saveTimer) clearTimeout(saveTimer);
      if (disposable) disposable.dispose();
      workbookRef.current = null;
      if (univerInstance) {
        const instToDispose = univerInstance;
        setTimeout(() => {
          try {
            instToDispose.dispose();
          } catch (e) {
            console.error("Error disposing Univer instance in cleanup:", e);
          }
        }, 0);
        if (univerRef.current === univerInstance) {
          univerRef.current = null;
        }
      }
    };
    // Intentionally re-init only when document ID changes
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [id]);

  return (
    <div 
      ref={containerRef} 
      id="univer-canvas-container" 
      className="w-full h-full border border-slate-200 rounded-xl overflow-hidden bg-white shadow-sm"
      style={{ height: '100%' }}
    />
  );
});
