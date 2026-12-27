import type { OfficeContext, WorkbenchConfig } from '../src/types';
import { IPC_CHANNELS } from '../src/shared/ipc';
import type { OfficeBridgeClient } from './officeBridgeClient';
import type { WindowManager } from './windowManager';

export function computeContextSignature(ctx: OfficeContext): string {
  return JSON.stringify({
    app: ctx.app,
    connected: ctx.connected,
    reason: ctx.reason,
    openApps: ctx.openApps,
    lockedHwnd: ctx.lockedHwnd,
    windows: ctx.windows?.map((w) => `${w.hwnd}:${w.title}`),
    undoAvailable: ctx.undoAvailable,
    wb: ctx.workbookName,
    sh: ctx.sheetName,
    shs: ctx.sheetNames,
    addr: ctx.selectionAddress,
    eff: ctx.effectiveAddress,
    used: ctx.usedRangeAddress,
    usr: ctx.usedStartRow,
    usc: ctx.usedStartCol,
    ur: ctx.usedRowCount,
    uc: ctx.usedColCount,
    cc: ctx.chartCount,
    fp: ctx.freezePanes,
    vals: ctx.values?.slice(0, 8),
    fmls: ctx.formulas?.slice(0, 8),
    doc: ctx.documentName,
    pc: ctx.paragraphCount,
    tc: ctx.tableCount,
    wc: ctx.wordCount,
    ws: ctx.selectionStart,
    we: ctx.selectionEnd,
    wt: ctx.selectionText?.slice(0, 200),
    wp: ctx.currentParagraphText?.slice(0, 200),
    wpc: ctx.paragraphCursorText?.slice(0, 200),
    wtbl: ctx.inTable && ctx.activeTable
      ? `${ctx.activeTable.tableIndex}:${ctx.activeTable.rowCount}x${ctx.activeTable.colCount}:${ctx.activeTable.startRow}-${ctx.activeTable.endRow}:${ctx.activeTable.startCol}-${ctx.activeTable.endCol}:${ctx.activeTable.cellCursorOffset ?? ''}-${ctx.activeTable.cellCursorEndOffset ?? ''}:${(ctx.activeTable.cellText || '').slice(0, 120)}`
      : '',
    wtbls: ctx.tablesPreview?.map((t) => `${t.tableIndex}:${t.rowCount}x${t.colCount}:${t.allowBreakAcrossPages}:${t.repeatHeaderRow}`),
    wlay: ctx.pageLayout
      ? `${ctx.pageLayout.paperSize}:${ctx.pageLayout.orientation}:${ctx.pageLayout.columns}:${ctx.pageLayout.marginsCm.top}-${ctx.pageLayout.marginsCm.left}`
      : '',
    ppt: ctx.presentationName,
    slide: ctx.currentSlideIndex,
    sc: ctx.slideCount,
    shIdx: ctx.selectedShapeIndex,
    pt: ctx.selectedText?.slice(0, 200),
    shapes: ctx.shapes?.map((s) => `${s.index}:${s.text.slice(0, 40)}`),
  });
}

export function buildContextRoute(targetApp: string, targetHwnd: number | null, forceFull = false): string {
  const params = new URLSearchParams();
  params.set('app', targetApp || 'auto');
  if (targetHwnd) params.set('hwnd', String(targetHwnd));
  if (forceFull) params.set('full', '1');
  return `/api/context?${params.toString()}`;
}

export class ContextPoller {
  private pollTimer: NodeJS.Timeout | null = null;
  private pollingInFlight = false;
  private lastAppliedMs = 0;
  private lastContextSig = '';
  public activeTargetApp = 'auto';
  public activeTargetHwnd: number | null = null;
  private lastConnected = true;

  constructor(
    private bridge: OfficeBridgeClient,
    private windowManager: WindowManager,
    private getConfig: () => WorkbenchConfig
  ) {}

  public resetSignature(): void {
    this.lastContextSig = '';
  }

  public setSignatureFromContext(ctx: OfficeContext): void {
    this.lastContextSig = computeContextSignature(ctx);
  }

  public start(): void {
    const baseMs = Math.max(350, Math.min(3000, this.getConfig().preferences.pollIntervalMs || 450));
    const interval = this.lastConnected ? baseMs : Math.max(1500, baseMs);
    if (this.pollTimer && interval === this.lastAppliedMs) return;
    if (this.pollTimer) clearInterval(this.pollTimer);
    this.lastAppliedMs = interval;
    this.pollTimer = setInterval(() => {
      void this.pollOnceNow();
    }, interval);
  }

  public async pollOnceNow(): Promise<void> {
    const win = this.windowManager.mainWindow;
    if (!win || win.isDestroyed() || this.pollingInFlight) return;
    if (!win.isVisible() || win.isMinimized()) return;
    this.pollingInFlight = true;
    try {
      const ctx = await this.bridge.request<OfficeContext>(
        'GET',
        buildContextRoute(this.activeTargetApp, this.activeTargetHwnd)
      );
      if (this.activeTargetHwnd !== null && ctx.lockedHwnd === null) {
        this.activeTargetHwnd = null;
        this.activeTargetApp = 'auto';
      }
      const nextConnected = Boolean(ctx.connected);
      if (nextConnected !== this.lastConnected) {
        this.lastConnected = nextConnected;
        this.start();
      }
      const sig = computeContextSignature(ctx);
      if (sig !== this.lastContextSig && !win.isDestroyed()) {
        this.lastContextSig = sig;
        win.webContents.send(IPC_CHANNELS.officeContextUpdate, ctx);
      }
      if (this.getConfig().preferences.autoDock && ctx.activeWindow) {
        this.windowManager.dockToOfficeWindow(ctx.activeWindow, false);
      }
    } catch (err) {
      if (this.lastConnected) {
        this.lastConnected = false;
        this.start();
      }
      const msg = err instanceof Error ? err.message : String(err);
      const errCtx: OfficeContext = {
        app: 'none',
        connected: false,
        openApps: [],
        windows: [],
        lockedHwnd: null,
        activeWindow: null,
        undoAvailable: 0,
        reason: `Office 桥接连接异常：${msg}`,
      };
      const sig = computeContextSignature(errCtx);
      if (sig !== this.lastContextSig && !win.isDestroyed()) {
        this.lastContextSig = sig;
        win.webContents.send(IPC_CHANNELS.officeContextUpdate, errCtx);
      }
    } finally {
      this.pollingInFlight = false;
    }
  }

  public stop(): void {
    if (this.pollTimer) {
      clearInterval(this.pollTimer);
      this.pollTimer = null;
    }
  }
}
