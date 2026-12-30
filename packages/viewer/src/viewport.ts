import type {
  CellRange,
  CellSelection,
  DocumentInfo,
  HeadlessRenderOptions,
  PageLink,
  SearchMatch,
  TextRun,
  TextSelectionRange,
  ViewerState,
  SpreadsheetViewportRange,
} from "./contracts.js";
import type { PageHit, PageRect, ViewportRect } from "./edit/types.js";
import { matchTopInPage, revealScrollTop } from "./search-reveal.js";
import { snapGraphemeOffset } from "./interaction.js";
import { SpreadsheetViewport } from "./spreadsheet-viewport.js";

import type { DocxHighlightMatch, DocxTextRunInfo } from "@silurus/ooxml/docx";

const BASE_WIDTH = 816;
const BASE_HEIGHT = 1056;
const PAGE_GAP = 24;
/** A press that moves further than this pans or selects; it is not a click on a link. */
const LINK_CLICK_SLOP = 4;
/** Page slots sit this far inside the spacer (top and left). */
const SLOT_INSET = 12;

export interface ViewportHost {
  readonly state: ViewerState;
  renderPage(
    pageIndex: number,
    target: HTMLCanvasElement,
    options: HeadlessRenderOptions,
  ): Promise<void>;
  renderSheetViewport(
    sheetIndex: number,
    target: HTMLCanvasElement,
    range: SpreadsheetViewportRange,
    options: HeadlessRenderOptions,
  ): Promise<void>;
  getTextRuns(
    pageIndex: number,
    signal?: AbortSignal,
  ): Promise<readonly TextRun[]>;
  /** The links to draw on a page; never rejects. */
  getLinks(pageIndex: number): Promise<readonly PageLink[]>;
  /** What the reader calls a page, for a link that goes there. */
  pageLabel(pageIndex: number): string;
  /** A link inside the document was followed. */
  onPageLink(pageIndex: number): void;
  getSearchMatches(pageIndex: number): readonly SearchMatch[];
  getActiveSearchMatch(): SearchMatch | undefined;
  onVisiblePage(pageIndex: number): void;
  onPan(panX: number, panY: number): void;
  onZoom(zoom: number): void;
  onTextSelection(range: TextSelectionRange): void;
  onCellSelection(selection: CellRange | CellSelection | null): void;
  getSelectionText(): string | undefined;
  /** Pages whose paint for content revision `revision` just finished. */
  onPainted(pages: readonly number[], revision: number): void;
}

interface ViewportStrategy {
  setDocument(info: DocumentInfo | undefined): void;
  /** New content of the same document: keeps zoom and scroll, re-renders. */
  replaceDocument(
    info: DocumentInfo,
    changedPages?: readonly number[],
    revision?: number,
  ): void;
  pageToClient(pageIndex: number, rect: PageRect): ViewportRect | undefined;
  clientToPage(clientX: number, clientY: number): PageHit | undefined;
  update(): void;
  panBy(deltaX: number, deltaY: number): void;
  goToPage(pageIndex: number): void;
  revealMatch(match: SearchMatch): Promise<void>;
  fitWidth(): number;
  fitPage(): number;
  destroy(): void;
}

export class AdaptiveViewport implements ViewportStrategy {
  readonly #container: HTMLElement;
  readonly #host: ViewportHost;
  readonly #options: {
    readonly overscan?: number;
    readonly layout?: "continuous" | "single";
  };
  #strategy: ViewportStrategy;
  #kind: "page" | "sheet" = "page";

  constructor(
    container: HTMLElement,
    host: ViewportHost,
    options: {
      readonly overscan?: number;
      readonly layout?: "continuous" | "single";
    },
  ) {
    this.#container = container;
    this.#host = host;
    this.#options = options;
    this.#strategy = new ViewerViewport(container, host, options);
  }

  setDocument(info: DocumentInfo | undefined): void {
    const nextKind = info?.unit === "sheet" ? "sheet" : "page";
    if (nextKind !== this.#kind) {
      this.#strategy.destroy();
      this.#kind = nextKind;
      this.#strategy =
        nextKind === "sheet"
          ? new SpreadsheetViewport(this.#container, this.#host)
          : new ViewerViewport(this.#container, this.#host, this.#options);
    }
    this.#strategy.setDocument(info);
  }

  replaceDocument(
    info: DocumentInfo,
    changedPages?: readonly number[],
    revision?: number,
  ): void {
    const nextKind = info.unit === "sheet" ? "sheet" : "page";
    if (nextKind !== this.#kind) this.setDocument(info);
    else this.#strategy.replaceDocument(info, changedPages, revision);
  }

  pageToClient(pageIndex: number, rect: PageRect): ViewportRect | undefined {
    return this.#strategy.pageToClient(pageIndex, rect);
  }

  clientToPage(clientX: number, clientY: number): PageHit | undefined {
    return this.#strategy.clientToPage(clientX, clientY);
  }

  update(): void {
    this.#strategy.update();
  }

  panBy(deltaX: number, deltaY: number): void {
    this.#strategy.panBy(deltaX, deltaY);
  }

  goToPage(pageIndex: number): void {
    this.#strategy.goToPage(pageIndex);
  }

  revealMatch(match: SearchMatch): Promise<void> {
    return this.#strategy.revealMatch(match);
  }

  fitWidth(): number {
    return this.#strategy.fitWidth();
  }

  fitPage(): number {
    return this.#strategy.fitPage();
  }

  destroy(): void {
    this.#strategy.destroy();
  }
}

interface PageSlot {
  readonly root: HTMLDivElement;
  readonly canvas: HTMLCanvasElement;
  readonly highlightLayer: HTMLDivElement;
  readonly textLayer: HTMLDivElement;
  readonly linkLayer: HTMLDivElement;
  /** The document the drawn links were read from; every edit brings a new one. */
  linkInfo?: DocumentInfo;
  controller?: AbortController;
  generation: number;
  renderKey?: string;
}

interface PointerPosition {
  readonly x: number;
  readonly y: number;
}

interface PageMetrics {
  readonly widths: readonly number[];
  readonly heights: readonly number[];
  readonly offsets: readonly number[];
  readonly totalHeight: number;
  readonly maxWidth: number;
}

export class ViewerViewport {
  readonly #host: ViewportHost;
  readonly #container: HTMLElement;
  readonly #root: HTMLDivElement;
  readonly #spacer: HTMLDivElement;
  readonly #slots = new Map<number, PageSlot>();
  readonly #overscan: number;
  readonly #layout: "continuous" | "single";
  readonly #onScroll = (): void => this.#handleScroll();
  readonly #onWheel = (event: WheelEvent): void => this.#handleWheel(event);
  readonly #onPointerDown = (event: PointerEvent): void =>
    this.#handlePointerDown(event);
  readonly #onPointerMove = (event: PointerEvent): void =>
    this.#handlePointerMove(event);
  readonly #onPointerUp = (event: PointerEvent): void =>
    this.#handlePointerUp(event);
  readonly #onClick = (event: MouseEvent): void => this.#handleClick(event);
  readonly #onKeyDown = (event: KeyboardEvent): void =>
    this.#handleKeyDown(event);
  readonly #onCopy = (event: ClipboardEvent): void => this.#handleCopy(event);
  readonly #onSelectionChange = (): void => this.#handleSelectionChange();
  readonly #pointers = new Map<number, PointerPosition>();
  #info: DocumentInfo | undefined;
  /** Per page: grows when that page's content changed, so only it re-renders. */
  #pageRevisions: number[] = [];
  /** The session revision the shown content belongs to; 0 before any edit. */
  #contentRevision = 0;
  /** Pages painted since the last `onPainted`, keyed by content revision. */
  #painted = new Map<number, Set<number>>();
  #paintedFlush = 0;
  #frame = 0;
  #resizeObserver: ResizeObserver | undefined;
  #destroyed = false;
  #appliedZoom: number;
  #zoomSettleTimer: ReturnType<typeof setTimeout> | undefined;
  #zoomGestureActive = false;
  #lastPanPointer: PointerPosition | undefined;
  #pressedAt: PointerPosition | undefined;
  #hoveredLink: HTMLAnchorElement | undefined;
  #pinchStart: { readonly distance: number; readonly zoom: number } | undefined;
  #cellAnchor:
    | {
        readonly sheetIndex: number;
        readonly row: number;
        readonly column: number;
      }
    | undefined;
  #cellFocus:
    | {
        readonly sheetIndex: number;
        readonly row: number;
        readonly column: number;
      }
    | undefined;
  #cellPointerId: number | undefined;

  constructor(
    container: HTMLElement,
    host: ViewportHost,
    options: {
      readonly overscan?: number;
      readonly layout?: "continuous" | "single";
    },
  ) {
    this.#container = container;
    this.#host = host;
    this.#overscan = Math.min(
      5,
      Math.max(0, Math.trunc(options.overscan ?? 1)),
    );
    this.#layout = options.layout ?? "continuous";
    this.#appliedZoom = host.state.zoom;
    this.#root = document.createElement("div");
    this.#root.dataset.zrimo = "viewport";
    this.#root.tabIndex = 0;
    this.#root.setAttribute("role", "application");
    this.#root.setAttribute("aria-label", "Document viewport");
    Object.assign(this.#root.style, {
      position: "relative",
      overflow: "auto",
      width: "100%",
      height: "100%",
      minHeight: "160px",
      background: "var(--zrimo-background, #e9edf2)",
      touchAction: "none",
      contain: "strict",
      scrollbarGutter: "stable both-edges",
    });
    this.#spacer = document.createElement("div");
    Object.assign(this.#spacer.style, {
      position: "relative",
      minWidth: `${BASE_WIDTH}px`,
    });
    this.#root.append(this.#spacer);
    this.#container.append(this.#root);
    this.#root.addEventListener("scroll", this.#onScroll, { passive: true });
    this.#root.addEventListener("wheel", this.#onWheel, { passive: false });
    this.#root.addEventListener("pointerdown", this.#onPointerDown);
    this.#root.addEventListener("pointermove", this.#onPointerMove);
    this.#root.addEventListener("pointerup", this.#onPointerUp);
    this.#root.addEventListener("pointercancel", this.#onPointerUp);
    this.#root.addEventListener("click", this.#onClick);
    this.#root.addEventListener("keydown", this.#onKeyDown);
    document.addEventListener("copy", this.#onCopy);
    document.addEventListener("selectionchange", this.#onSelectionChange);
    if (typeof ResizeObserver !== "undefined") {
      this.#resizeObserver = new ResizeObserver(() => this.schedule());
      this.#resizeObserver.observe(this.#root);
    }
  }

  setDocument(info: DocumentInfo | undefined): void {
    this.#info = info;
    this.#pageRevisions = [];
    this.#contentRevision = 0;
    this.#painted.clear();
    this.#appliedZoom = this.#host.state.zoom;
    this.#root.scrollTo({ left: 0, top: 0 });
    this.#clearSlots();
    this.schedule();
  }

  replaceDocument(
    info: DocumentInfo,
    changedPages?: readonly number[],
    revision?: number,
  ): void {
    // The viewer retires the old adapter after this synchronous handoff.
    // Unfinished paints still belong to that adapter, even on unchanged pages.
    for (const slot of this.#slots.values()) {
      if (!slot.controller) continue;
      slot.controller.abort();
      delete slot.controller;
      delete slot.renderKey;
    }
    const previous = this.#info;
    const painted = this.#painted.get(this.#contentRevision);
    this.#painted.clear();
    this.#info = info;
    this.#contentRevision = revision ?? this.#contentRevision + 1;
    // Only pages whose content or size changed get a new render key; the
    // others keep their bitmaps. A changed page count shifts everything
    // from the first changed page on.
    const countChanged = previous?.pageCount !== info.pageCount;
    const from =
      changedPages === undefined
        ? 0
        : countChanged
          ? Math.min(...changedPages, info.pageCount)
          : Number.POSITIVE_INFINITY;
    const changed = new Set(changedPages ?? []);
    for (let pageIndex = 0; pageIndex < info.pageCount; pageIndex += 1) {
      const size = info.pageSizes?.[pageIndex];
      const before = previous?.pageSizes?.[pageIndex];
      const resized =
        size?.width !== before?.width || size?.height !== before?.height;
      if (pageIndex >= from || changed.has(pageIndex) || resized) {
        this.#pageRevisions[pageIndex] =
          (this.#pageRevisions[pageIndex] ?? 0) + 1;
      } else if (painted?.has(pageIndex) && this.#slots.has(pageIndex)) {
        // A completed, retained page is still current. Carry its queued
        // notification forward instead of losing it at the next frame.
        this.#markPainted(pageIndex, this.#contentRevision);
      }
    }
    // Slots stay mounted and repaint in place; the browser clamps the scroll
    // position itself once the spacer takes the new document's height.
    this.schedule();
  }

  pageToClient(pageIndex: number, rect: PageRect): ViewportRect | undefined {
    const page = this.#mountedPage(pageIndex);
    if (!page) return undefined;
    return {
      left: page.left + rect.x * page.scale,
      top: page.top + rect.y * page.scale,
      width: rect.width * page.scale,
      height: rect.height * page.scale,
    };
  }

  clientToPage(clientX: number, clientY: number): PageHit | undefined {
    for (const pageIndex of this.#slots.keys()) {
      const page = this.#mountedPage(pageIndex);
      if (
        !page ||
        clientX < page.left ||
        clientX >= page.left + page.width ||
        clientY < page.top ||
        clientY >= page.top + page.height
      )
        continue;
      return {
        pageIndex,
        point: {
          x: (clientX - page.left) / page.scale,
          y: (clientY - page.top) / page.scale,
        },
      };
    }
    return undefined;
  }

  /**
   * Client-space box of a mounted page and its page-space scale, read from
   * the DOM so it matches what is painted rather than what is scheduled.
   */
  #mountedPage(pageIndex: number):
    | {
        readonly left: number;
        readonly top: number;
        readonly width: number;
        readonly height: number;
        readonly scale: number;
      }
    | undefined {
    const slot = this.#slots.get(pageIndex);
    if (!slot || !this.#info) return undefined;
    const box = slot.root.getBoundingClientRect();
    const natural = naturalPageSize(this.#info, pageIndex);
    if (box.width <= 0 || box.height <= 0) return undefined;
    return {
      left: box.left,
      top: box.top,
      width: box.width,
      height: box.height,
      scale: box.width / natural.width,
    };
  }

  update(): void {
    const zoom = this.#host.state.zoom;
    if (
      this.#info &&
      this.#layout === "continuous" &&
      zoom !== this.#appliedZoom
    ) {
      const oldMetrics = pageMetrics(this.#info, this.#appliedZoom);
      const newMetrics = pageMetrics(this.#info, zoom);
      const pageIndex = pageAtOffset(oldMetrics, this.#root.scrollTop);
      const oldTop = oldMetrics.offsets[pageIndex] ?? 0;
      const newTop = newMetrics.offsets[pageIndex] ?? 0;
      this.#root.scrollTop =
        newTop + ((this.#root.scrollTop - oldTop) * zoom) / this.#appliedZoom;
    }
    this.#appliedZoom = zoom;
    this.schedule();
  }

  panBy(deltaX: number, deltaY: number): void {
    this.#root.scrollLeft += deltaX;
    this.#root.scrollTop += deltaY;
    this.#host.onPan(this.#root.scrollLeft, this.#root.scrollTop);
    this.schedule();
  }

  goToPage(pageIndex: number): void {
    if (this.#layout === "continuous") {
      const metrics = pageMetrics(this.#info, this.#host.state.zoom);
      this.#root.scrollTop = metrics.offsets[Math.max(0, pageIndex)] ?? 0;
    }
    this.schedule();
  }

  /**
   * Scroll so the match itself is in view, not just its page: a page can be
   * taller than the viewport, and a search that only lands on the page top
   * leaves a match further down invisible until the reader scrolls. Resolves
   * once the text runs are known; a navigation that happened meanwhile wins.
   */
  async revealMatch(match: SearchMatch): Promise<void> {
    if (this.#layout !== "continuous" || !this.#info) return;
    let runs: readonly TextRun[];
    try {
      runs = await this.#host.getTextRuns(match.pageIndex);
    } catch {
      return;
    }
    if (this.#destroyed || this.#host.state.pageIndex !== match.pageIndex)
      return;
    const top = matchTopInPage(runs, match);
    if (top === undefined) return;
    const zoom = this.#host.state.zoom;
    const metrics = pageMetrics(this.#info, zoom);
    this.#root.scrollTop = revealScrollTop({
      pageTop: metrics.offsets[match.pageIndex] ?? 0,
      matchTop: SLOT_INSET + top * zoom,
      viewportHeight: this.#root.clientHeight,
    });
    this.schedule();
  }

  fitWidth(): number {
    const size = naturalPageSize(this.#info, this.#host.state.pageIndex);
    return Math.max(
      0.1,
      Math.min(8, (this.#root.clientWidth - 24) / size.width),
    );
  }

  fitPage(): number {
    const size = naturalPageSize(this.#info, this.#host.state.pageIndex);
    return Math.max(
      0.1,
      Math.min(
        8,
        (this.#root.clientWidth - 24) / size.width,
        (this.#root.clientHeight - 24) / size.height,
      ),
    );
  }

  /** Collects finished paints and reports them once per frame, newest content only. */
  #markPainted(pageIndex: number, contentRevision: number): void {
    if (contentRevision !== this.#contentRevision) return;
    let pages = this.#painted.get(contentRevision);
    if (!pages) {
      pages = new Set();
      this.#painted.clear();
      this.#painted.set(contentRevision, pages);
    }
    pages.add(pageIndex);
    if (this.#paintedFlush) return;
    this.#paintedFlush = requestAnimationFrame(() => {
      this.#paintedFlush = 0;
      const current = this.#painted.get(this.#contentRevision);
      this.#painted.clear();
      if (!current || current.size === 0 || this.#destroyed) return;
      this.#host.onPainted(
        [...current].sort((a, b) => a - b),
        this.#contentRevision,
      );
    });
  }

  schedule(): void {
    if (this.#destroyed || this.#frame) return;
    this.#frame = requestAnimationFrame(() => {
      this.#frame = 0;
      this.#renderVisible();
    });
  }

  destroy(): void {
    if (this.#destroyed) return;
    this.#destroyed = true;
    if (this.#frame) cancelAnimationFrame(this.#frame);
    if (this.#paintedFlush) cancelAnimationFrame(this.#paintedFlush);
    if (this.#zoomSettleTimer) clearTimeout(this.#zoomSettleTimer);
    this.#resizeObserver?.disconnect();
    this.#root.removeEventListener("scroll", this.#onScroll);
    this.#root.removeEventListener("wheel", this.#onWheel);
    this.#root.removeEventListener("pointerdown", this.#onPointerDown);
    this.#root.removeEventListener("pointermove", this.#onPointerMove);
    this.#root.removeEventListener("pointerup", this.#onPointerUp);
    this.#root.removeEventListener("pointercancel", this.#onPointerUp);
    this.#root.removeEventListener("click", this.#onClick);
    this.#root.removeEventListener("keydown", this.#onKeyDown);
    document.removeEventListener("copy", this.#onCopy);
    document.removeEventListener("selectionchange", this.#onSelectionChange);
    this.#clearSlots();
    this.#root.remove();
  }

  #renderVisible(): void {
    const info = this.#info;
    const state = this.#host.state;
    if (!info || state.status !== "ready") {
      this.#spacer.style.height = "0px";
      this.#clearSlots();
      return;
    }
    const count = info.pageCount;
    const metrics = pageMetrics(info, state.zoom);
    this.#spacer.style.height =
      this.#layout === "single" ? "100%" : `${metrics.totalHeight}px`;
    this.#spacer.style.minWidth = `${metrics.maxWidth + 24}px`;
    const range =
      this.#layout === "single"
        ? { start: state.pageIndex, end: state.pageIndex + 1 }
        : visiblePageRange(
            this.#root.scrollTop,
            this.#root.clientHeight,
            metrics,
            this.#overscan,
          );
    for (const [pageIndex, slot] of this.#slots)
      if (pageIndex < range.start || pageIndex >= range.end) {
        slot.controller?.abort();
        slot.root.remove();
        this.#slots.delete(pageIndex);
        for (const pages of this.#painted.values()) pages.delete(pageIndex);
      }
    for (let pageIndex = range.start; pageIndex < range.end; pageIndex += 1) {
      const slot = this.#slots.get(pageIndex) ?? this.#createSlot(pageIndex);
      const width = metrics.widths[pageIndex] ?? BASE_WIDTH * state.zoom;
      const height = metrics.heights[pageIndex] ?? BASE_HEIGHT * state.zoom;
      const top =
        this.#layout === "single"
          ? SLOT_INSET
          : (metrics.offsets[pageIndex] ?? 0) + SLOT_INSET;
      const contentWidth = Math.max(
        this.#root.clientWidth,
        metrics.maxWidth + 24,
      );
      slot.root.style.top = `${top}px`;
      slot.root.style.left = `${Math.max(12, (contentWidth - width) / 2)}px`;
      slot.root.style.width = `${width}px`;
      slot.root.style.minHeight = `${height}px`;
      slot.root.style.transform = "none";
      if (slot.linkInfo !== info) void this.#renderLinks(pageIndex, slot, info);
      const highlights = this.#host
        .getSearchMatches(pageIndex)
        .map((match) => `${match.start}:${match.end}`)
        .join(",");
      const renderKey = `${this.#pageRevisions[pageIndex] ?? 0}:${state.zoom}:${window.devicePixelRatio || 1}:${highlights}`;
      if (
        slot.renderKey === undefined ||
        (!this.#zoomGestureActive && slot.renderKey !== renderKey)
      ) {
        slot.renderKey = renderKey;
        this.#renderSlot(pageIndex, slot);
      }
    }
  }

  #createSlot(pageIndex: number): PageSlot {
    const root = document.createElement("div");
    Object.assign(root.style, {
      position: "absolute",
      background: "white",
      boxShadow: "0 2px 8px rgb(16 24 40 / 18%)",
      overflow: "hidden",
      cursor: "text",
    });
    root.dataset.pageIndex = String(pageIndex);
    const canvas = document.createElement("canvas");
    Object.assign(canvas.style, {
      display: "block",
      width: "100%",
      height: "auto",
      maxWidth: "none",
    });
    const textLayer = document.createElement("div");
    const highlightLayer = document.createElement("div");
    const linkLayer = document.createElement("div");
    textLayer.dataset.zrimoLayer = "text";
    highlightLayer.dataset.zrimoLayer = "highlight";
    linkLayer.dataset.zrimoLayer = "link";
    for (const layer of [highlightLayer, textLayer, linkLayer])
      Object.assign(layer.style, {
        position: "absolute",
        inset: "0",
        overflow: "hidden",
      });
    // The pointer passes through links too, so that a selection can start on
    // one; `#linkAt` finds the link under it instead.
    for (const layer of [highlightLayer, linkLayer])
      Object.assign(layer.style, {
        pointerEvents: "none",
        userSelect: "none",
      });
    textLayer.style.userSelect = "text";
    root.append(canvas, highlightLayer, textLayer, linkLayer);
    this.#spacer.append(root);
    const slot = {
      root,
      canvas,
      highlightLayer,
      textLayer,
      linkLayer,
      generation: 0,
    };
    this.#slots.set(pageIndex, slot);
    return slot;
  }

  async #renderSlot(pageIndex: number, slot: PageSlot): Promise<void> {
    slot.controller?.abort();
    const controller = new AbortController();
    slot.controller = controller;
    const generation = ++slot.generation;
    const zoom = this.#host.state.zoom;
    const devicePixelRatio = window.devicePixelRatio || 1;
    const pageRevision = this.#pageRevisions[pageIndex] ?? 0;
    const contentRevision = this.#contentRevision;
    // Adapters resize and paint their target asynchronously. Never give them
    // the visible canvas: resizing clears it before the next frame is ready.
    const canvas = document.createElement("canvas");
    const textLayer = document.createElement("div");
    const highlightLayer = document.createElement("div");
    textLayer.style.cssText = slot.textLayer.style.cssText;
    highlightLayer.style.cssText = slot.highlightLayer.style.cssText;
    const isCurrent = (): boolean =>
      !this.#destroyed &&
      !controller.signal.aborted &&
      this.#slots.get(pageIndex) === slot &&
      slot.controller === controller &&
      slot.generation === generation &&
      (this.#pageRevisions[pageIndex] ?? 0) === pageRevision &&
      this.#host.state.zoom === zoom &&
      (window.devicePixelRatio || 1) === devicePixelRatio;
    let rendering: Promise<void> | undefined;
    try {
      rendering = this.#host.renderPage(pageIndex, canvas, {
        zoom,
        devicePixelRatio,
        priority:
          pageIndex === this.#host.state.pageIndex ? "visible" : "adjacent",
        signal: controller.signal,
      });
      const preparingText = this.#host
        .getTextRuns(pageIndex, controller.signal)
        .then(async (runs) => {
          await rendering;
          if (!isCurrent()) return;
          await this.#buildTextLayers(
            textLayer,
            highlightLayer,
            pageIndex,
            runs,
            zoom,
            controller.signal,
          );
        })
        .then(
          () => true,
          (error: unknown) => {
            if (isCurrent())
              slot.root.dataset.renderError =
                error instanceof Error ? error.message : String(error);
            // A valid raster still publishes without unavailable geometry.
            // Never retain partial or previous text/highlight hit targets.
            for (const layer of [textLayer, highlightLayer]) {
              layer.replaceChildren();
              resetOverlay(layer);
            }
            return false;
          },
        );
      const [, textReady] = await Promise.all([rendering, preparingText]);
      if (!isCurrent()) return;
      const context = slot.canvas.getContext("2d");
      if (!context) throw new Error("Canvas 2D context is unavailable");
      // Publish the completed raster and its matching text geometry in one
      // synchronous commit, keeping the mounted page and layer identities.
      slot.canvas.width = canvas.width;
      slot.canvas.height = canvas.height;
      context.drawImage(canvas, 0, 0);
      replaceTextLayer(slot.textLayer, textLayer);
      replaceTextLayer(slot.highlightLayer, highlightLayer);
      const cssWidth = canvas.width / devicePixelRatio;
      const cssHeight = canvas.height / devicePixelRatio;
      slot.root.style.width = `${cssWidth}px`;
      slot.root.style.height = `${cssHeight}px`;
      if (textReady) delete slot.root.dataset.renderError;
      this.#markPainted(pageIndex, contentRevision);
    } catch (error) {
      if (isCurrent()) {
        slot.root.dataset.renderError =
          error instanceof Error ? error.message : String(error);
      }
      controller.abort();
    } finally {
      // A cancelled adapter may still be writing. Release its backing store
      // only once it has stopped, without affecting the committed page.
      await rendering?.catch(() => undefined);
      canvas.width = 0;
      canvas.height = 0;
      if (slot.controller === controller) delete slot.controller;
    }
  }

  async #renderLinks(
    pageIndex: number,
    slot: PageSlot,
    info: DocumentInfo,
  ): Promise<void> {
    slot.linkInfo = info;
    const links = await this.#host.getLinks(pageIndex);
    if (slot.linkInfo !== info) return;
    const size = naturalPageSize(info, pageIndex);
    // Like the canvas, the layer takes its height from the page's width: the
    // slot keeps its old height until a zoom is repainted.
    Object.assign(slot.linkLayer.style, {
      bottom: "auto",
      aspectRatio: `${size.width} / ${size.height}`,
    });
    slot.linkLayer.replaceChildren(
      ...links.map((link) => this.#createLink(link, size)),
    );
  }

  #createLink(
    { target, x, y, width, height }: PageLink,
    page: { readonly width: number; readonly height: number },
  ): HTMLAnchorElement {
    const anchor = document.createElement("a");
    if (target.kind === "external") {
      anchor.href = target.url;
      anchor.target = "_blank";
      anchor.rel = "noopener noreferrer";
      anchor.setAttribute("aria-label", target.url);
    } else {
      const pageIndex = target.pageIndex ?? 0;
      anchor.href = "#";
      anchor.setAttribute("aria-label", this.#host.pageLabel(pageIndex));
      anchor.addEventListener("click", (event) => {
        event.preventDefault();
        // The page that held a focused link may be unmounted by the jump.
        this.#root.focus({ preventScroll: true });
        this.#host.onPageLink(pageIndex);
      });
    }
    // Shares of the page, so that the box follows zoom without a rebuild.
    Object.assign(anchor.style, {
      position: "absolute",
      left: `${(x / page.width) * 100}%`,
      top: `${(y / page.height) * 100}%`,
      width: `${(width / page.width) * 100}%`,
      height: `${(height / page.height) * 100}%`,
    });
    return anchor;
  }

  /**
   * The link under a point of the window. A box reaches no further than its
   * page, and of overlapping ones the last is on top, as PDF draws them.
   */
  #linkAt(clientX: number, clientY: number): HTMLAnchorElement | undefined {
    const hit = this.clientToPage(clientX, clientY);
    const slot = hit && this.#slots.get(hit.pageIndex);
    return Array.from(slot?.linkLayer.querySelectorAll("a") ?? [])
      .reverse()
      .find((anchor) => {
        const box = anchor.getBoundingClientRect();
        return (
          clientX >= box.left &&
          clientX <= box.right &&
          clientY >= box.top &&
          clientY <= box.bottom
        );
      });
  }

  #handleClick(event: MouseEvent): void {
    // Enter on a focused link clicks the anchor itself, which needs no help.
    if (event.target instanceof HTMLAnchorElement) return;
    const pressed = this.#pressedAt;
    if (
      !pressed ||
      Math.hypot(event.clientX - pressed.x, event.clientY - pressed.y) >
        LINK_CLICK_SLOP
    )
      return;
    const { ctrlKey, metaKey, shiftKey, altKey } = event;
    this.#linkAt(event.clientX, event.clientY)?.dispatchEvent(
      new MouseEvent("click", {
        cancelable: true,
        ctrlKey,
        metaKey,
        shiftKey,
        altKey,
      }),
    );
  }

  /** Shows the hand and the address over a link, which takes no hover of its own. */
  #showLinkUnderPointer(event: PointerEvent): void {
    const link = this.#linkAt(event.clientX, event.clientY);
    if (link === this.#hoveredLink) return;
    this.#hoveredLink = link;
    for (const { root, linkLayer } of this.#slots.values()) {
      const hovered = link?.parentElement === linkLayer;
      root.style.cursor = hovered ? "pointer" : "text";
      root.title = (hovered && link.getAttribute("aria-label")) || "";
    }
  }

  async #buildTextLayers(
    textLayer: HTMLDivElement,
    highlightLayer: HTMLDivElement,
    pageIndex: number,
    runs: readonly TextRun[],
    zoom: number,
    signal: AbortSignal,
  ): Promise<void> {
    textLayer.replaceChildren();
    highlightLayer.replaceChildren();
    const matches = this.#host.getSearchMatches(pageIndex);
    if (runs.length > 0 && runs.every(isDocxTextRun)) {
      const coordinateWidth = runs[0]!.coordinateWidth;
      const coordinateHeight = runs[0]!.coordinateHeight;
      scaleOverlay(textLayer, coordinateWidth, coordinateHeight, zoom);
      scaleOverlay(highlightLayer, coordinateWidth, coordinateHeight, zoom);
      const { buildDocxHighlightLayer, buildDocxTextLayer } =
        await import("@silurus/ooxml/docx");
      if (signal.aborted) return;
      const docxRuns = runs.map(toDocxTextRunInfo);
      const measureForFont = textMeasureFactory();
      buildDocxHighlightLayer(
        highlightLayer,
        docxRuns,
        toDocxHighlightMatches(runs, matches),
        coordinateWidth,
        coordinateHeight,
        measureForFont,
        { match: "rgb(255 215 0 / 45%)" },
      );
      buildDocxTextLayer(
        textLayer,
        docxRuns,
        coordinateWidth,
        coordinateHeight,
        undefined,
        measureForFont,
      );
      annotateTextSpans(textLayer, pageIndex, runs);
      return;
    }

    if (runs.length > 0 && runs.every(isPdfTextRun)) {
      const coordinateWidth = runs[0]!.coordinateWidth;
      const coordinateHeight = runs[0]!.coordinateHeight;
      scaleOverlay(textLayer, coordinateWidth, coordinateHeight, zoom);
      scaleOverlay(highlightLayer, coordinateWidth, coordinateHeight, zoom);
      buildPdfTextLayers(textLayer, highlightLayer, pageIndex, runs, matches);
      return;
    }

    resetOverlay(textLayer);
    resetOverlay(highlightLayer);
    let logicalOffset = 0;
    for (const run of runs) {
      const logicalStart = run.logicalStart ?? logicalOffset;
      const logicalEnd = run.logicalEnd ?? logicalStart + run.text.length;
      const span = document.createElement("span");
      span.textContent = run.text;
      span.dataset.pageIndex = String(pageIndex);
      span.dataset.start = String(logicalStart);
      span.dataset.end = String(logicalEnd);
      if (run.row !== undefined) span.dataset.row = String(run.row);
      if (run.column !== undefined) span.dataset.column = String(run.column);
      Object.assign(span.style, {
        position: "absolute",
        left: `${run.x * zoom}px`,
        top: `${run.y * zoom}px`,
        width: `${Math.max(1, run.width * zoom)}px`,
        height: `${Math.max(1, run.height * zoom)}px`,
        color: "transparent",
        whiteSpace: "pre",
        lineHeight: `${Math.max(1, run.height * zoom)}px`,
        direction: run.direction ?? "ltr",
        font: run.font,
        fontSize:
          run.font === undefined && run.fontSize !== undefined
            ? `${run.fontSize * zoom}px`
            : undefined,
        letterSpacing:
          run.letterSpacingPx === undefined
            ? undefined
            : `${run.letterSpacingPx * zoom}px`,
        transform: run.transform,
        transformOrigin: run.transform ? "top left" : undefined,
      });
      textLayer.append(span);
      if (
        matches.some(
          (match) => match.start < logicalEnd && match.end > logicalStart,
        )
      ) {
        const highlight = document.createElement("div");
        Object.assign(highlight.style, {
          position: "absolute",
          left: `${run.x * zoom}px`,
          top: `${run.y * zoom}px`,
          width: `${Math.max(1, run.width * zoom)}px`,
          height: `${Math.max(1, run.height * zoom)}px`,
          background: "var(--zrimo-highlight, rgb(255 215 0 / 45%))",
          pointerEvents: "none",
        });
        highlightLayer.append(highlight);
      }
      logicalOffset = logicalEnd;
    }
  }

  #handleScroll(): void {
    const state = this.#host.state;
    if (this.#layout === "continuous" && state.pageCount > 0) {
      const metrics = pageMetrics(this.#info, state.zoom);
      const visible = pageAtOffset(
        metrics,
        this.#root.scrollTop + this.#root.clientHeight * 0.35,
      );
      if (visible !== state.pageIndex) this.#host.onVisiblePage(visible);
    }
    this.#host.onPan(this.#root.scrollLeft, this.#root.scrollTop);
    this.schedule();
  }

  #handleWheel(event: WheelEvent): void {
    if (!event.ctrlKey && !event.metaKey) return;
    event.preventDefault();
    const factor = Math.exp(-event.deltaY * 0.002);
    this.#deferCrispRender();
    this.#host.onZoom(this.#host.state.zoom * factor);
  }

  #handlePointerDown(event: PointerEvent): void {
    this.#pressedAt = { x: event.clientX, y: event.clientY };
    const target = event.target as HTMLElement;
    const row = Number(target.dataset.row);
    const column = Number(target.dataset.column);
    if (
      Number.isInteger(row) &&
      row > 0 &&
      Number.isInteger(column) &&
      column > 0
    ) {
      this.#root.focus({ preventScroll: true });
      const cell = { sheetIndex: this.#host.state.pageIndex, row, column };
      this.#cellAnchor = cell;
      this.#cellFocus = cell;
      this.#cellPointerId = event.pointerId;
      this.#selectCellRange(cell);
      this.#capturePointer(event);
      return;
    }
    if (event.button !== 0 || target.closest("[data-start]")) return;
    event.preventDefault();
    this.#cellAnchor = undefined;
    this.#cellFocus = undefined;
    this.#root.focus({ preventScroll: true });
    this.#pointers.set(event.pointerId, { x: event.clientX, y: event.clientY });
    this.#capturePointer(event);
    if (this.#pointers.size === 1)
      this.#lastPanPointer = { x: event.clientX, y: event.clientY };
    else if (this.#pointers.size === 2) {
      this.#pinchStart = {
        distance: pointerDistance(this.#pointers),
        zoom: this.#host.state.zoom,
      };
      this.#lastPanPointer = undefined;
    }
  }

  #handlePointerMove(event: PointerEvent): void {
    if (event.buttons === 0) this.#showLinkUnderPointer(event);
    if (
      this.#cellPointerId === event.pointerId &&
      this.#cellAnchor &&
      this.#cellFocus
    ) {
      const target = document.elementFromPoint(
        event.clientX,
        event.clientY,
      ) as HTMLElement | null;
      const cell = target?.closest<HTMLElement>("[data-row][data-column]");
      const row = Number(cell?.dataset.row);
      const column = Number(cell?.dataset.column);
      if (
        Number.isInteger(row) &&
        row > 0 &&
        Number.isInteger(column) &&
        column > 0
      ) {
        this.#cellFocus = {
          sheetIndex: this.#cellAnchor.sheetIndex,
          row,
          column,
        };
        this.#selectCellRange(this.#cellFocus);
      }
      return;
    }
    if (!this.#pointers.has(event.pointerId)) return;
    this.#pointers.set(event.pointerId, { x: event.clientX, y: event.clientY });
    if (this.#pointers.size >= 2 && this.#pinchStart) {
      event.preventDefault();
      const distance = pointerDistance(this.#pointers);
      if (this.#pinchStart.distance > 0) {
        this.#deferCrispRender();
        this.#host.onZoom(
          this.#pinchStart.zoom * (distance / this.#pinchStart.distance),
        );
      }
      return;
    }
    const previous = this.#lastPanPointer;
    if (previous)
      this.panBy(previous.x - event.clientX, previous.y - event.clientY);
    this.#lastPanPointer = { x: event.clientX, y: event.clientY };
  }

  #handlePointerUp(event: PointerEvent): void {
    if (this.#cellPointerId === event.pointerId) {
      this.#cellPointerId = undefined;
      this.#releasePointer(event.pointerId);
      return;
    }
    this.#pointers.delete(event.pointerId);
    this.#releasePointer(event.pointerId);
    if (this.#pointers.size < 2) this.#pinchStart = undefined;
    this.#lastPanPointer = this.#pointers.values().next().value as
      PointerPosition | undefined;
  }

  #handleKeyDown(event: KeyboardEvent): void {
    if (event.shiftKey && this.#cellAnchor && this.#cellFocus) {
      const delta = keyCellDelta(event.key);
      if (delta) {
        event.preventDefault();
        this.#cellFocus = {
          ...this.#cellFocus,
          row: Math.max(1, this.#cellFocus.row + delta.row),
          column: Math.max(1, this.#cellFocus.column + delta.column),
        };
        this.#selectCellRange(this.#cellFocus);
        return;
      }
    }
    const pageStep = Math.max(48, this.#root.clientHeight * 0.9);
    switch (event.key) {
      case "PageDown":
        event.preventDefault();
        if (this.#layout === "single")
          this.#host.onVisiblePage(
            Math.min(
              this.#host.state.pageCount - 1,
              this.#host.state.pageIndex + 1,
            ),
          );
        else this.panBy(0, pageStep);
        break;
      case "PageUp":
        event.preventDefault();
        if (this.#layout === "single")
          this.#host.onVisiblePage(Math.max(0, this.#host.state.pageIndex - 1));
        else this.panBy(0, -pageStep);
        break;
      case "ArrowDown":
        event.preventDefault();
        this.panBy(0, 48);
        break;
      case "ArrowUp":
        event.preventDefault();
        this.panBy(0, -48);
        break;
      case "ArrowRight":
        event.preventDefault();
        this.panBy(48, 0);
        break;
      case "ArrowLeft":
        event.preventDefault();
        this.panBy(-48, 0);
        break;
      case "+":
      case "=":
        if (event.ctrlKey || event.metaKey) {
          event.preventDefault();
          this.#host.onZoom(this.#host.state.zoom * 1.2);
        }
        break;
      case "-":
        if (event.ctrlKey || event.metaKey) {
          event.preventDefault();
          this.#host.onZoom(this.#host.state.zoom / 1.2);
        }
        break;
    }
  }

  #handleCopy(event: ClipboardEvent): void {
    if (
      document.activeElement !== this.#root &&
      !this.#root.contains(document.activeElement)
    )
      return;
    const text = this.#host.getSelectionText();
    if (text === undefined) return;
    if (event.clipboardData) {
      event.preventDefault();
      event.clipboardData.setData("text/plain", text);
      return;
    }
    void globalThis.navigator?.clipboard?.writeText(text).catch(() => {});
  }

  #selectCellRange(focus: {
    readonly sheetIndex: number;
    readonly row: number;
    readonly column: number;
  }): void {
    const anchor = this.#cellAnchor ?? focus;
    this.#host.onCellSelection({
      sheetIndex: anchor.sheetIndex,
      startRow: anchor.row,
      startColumn: anchor.column,
      endRow: focus.row,
      endColumn: focus.column,
    });
  }

  #capturePointer(event: PointerEvent): void {
    try {
      this.#root.setPointerCapture(event.pointerId);
    } catch {
      // Synthetic events and older engines may not expose an active pointer.
    }
  }

  #releasePointer(pointerId: number): void {
    try {
      if (this.#root.hasPointerCapture(pointerId))
        this.#root.releasePointerCapture(pointerId);
    } catch {
      // Pointer may already have been released by the browser.
    }
  }

  #deferCrispRender(): void {
    this.#zoomGestureActive = true;
    if (this.#zoomSettleTimer) clearTimeout(this.#zoomSettleTimer);
    this.#zoomSettleTimer = setTimeout(() => {
      this.#zoomSettleTimer = undefined;
      this.#zoomGestureActive = false;
      this.schedule();
    }, 120);
  }

  #handleSelectionChange(): void {
    const selection = document.getSelection();
    if (!selection || selection.isCollapsed || selection.rangeCount === 0)
      return;
    const range = selection.getRangeAt(0);
    const start = parentTextSpan(range.startContainer);
    const end = parentTextSpan(range.endContainer);
    if (
      !start ||
      !end ||
      !this.#root.contains(start) ||
      !this.#root.contains(end)
    )
      return;
    const startPageIndex = Number(start.dataset.pageIndex);
    const endPageIndex = Number(end.dataset.pageIndex);
    const startText = start.textContent ?? "";
    const endText = end.textContent ?? "";
    const rawStartOffset = endpointOffset(
      start,
      range.startContainer,
      range.startOffset,
    );
    const rawEndOffset = endpointOffset(
      end,
      range.endContainer,
      range.endOffset,
    );
    const snappedStartOffset = snapGraphemeOffset(
      startText,
      rawStartOffset,
      "start",
    );
    const snappedEndOffset = snapGraphemeOffset(endText, rawEndOffset, "end");
    if (
      rawStartOffset !== snappedStartOffset ||
      rawEndOffset !== snappedEndOffset
    ) {
      const startNode = firstTextNode(start);
      const endNode = firstTextNode(end);
      if (startNode && endNode) {
        const adjusted = document.createRange();
        adjusted.setStart(startNode, snappedStartOffset);
        adjusted.setEnd(endNode, snappedEndOffset);
        selection.removeAllRanges();
        selection.addRange(adjusted);
      }
    }
    const startOffset = Number(start.dataset.start) + snappedStartOffset;
    const endOffset = Number(end.dataset.start) + snappedEndOffset;
    this.#host.onTextSelection({
      startPageIndex,
      startOffset,
      endPageIndex,
      endOffset,
    });
  }

  #clearSlots(): void {
    this.#painted.clear();
    for (const slot of this.#slots.values()) {
      slot.controller?.abort();
      slot.root.remove();
    }
    this.#slots.clear();
  }
}

function replaceTextLayer(
  target: HTMLDivElement,
  source: HTMLDivElement,
): void {
  const children = document.createDocumentFragment();
  while (source.firstChild) children.append(source.firstChild);
  target.style.cssText = source.style.cssText;
  target.replaceChildren(children);
}

function naturalPageSize(
  info: DocumentInfo | undefined,
  pageIndex: number,
): { readonly width: number; readonly height: number } {
  const candidate = info?.pageSizes?.[pageIndex];
  return candidate &&
    Number.isFinite(candidate.width) &&
    candidate.width > 0 &&
    Number.isFinite(candidate.height) &&
    candidate.height > 0
    ? candidate
    : { width: BASE_WIDTH, height: BASE_HEIGHT };
}

function pageMetrics(
  info: DocumentInfo | undefined,
  zoom: number,
): PageMetrics {
  const count = info?.pageCount ?? 0;
  const widths: number[] = [];
  const heights: number[] = [];
  const offsets: number[] = [];
  let top = 0;
  let maxWidth = 1;
  for (let pageIndex = 0; pageIndex < count; pageIndex += 1) {
    const size = naturalPageSize(info, pageIndex);
    const width = size.width * zoom;
    const height = size.height * zoom;
    offsets.push(top);
    widths.push(width);
    heights.push(height);
    maxWidth = Math.max(maxWidth, width);
    top += height + PAGE_GAP;
  }
  return {
    widths,
    heights,
    offsets,
    totalHeight: Math.max(1, top),
    maxWidth,
  };
}

function pageAtOffset(metrics: PageMetrics, offset: number): number {
  if (metrics.offsets.length === 0) return 0;
  const target = Math.max(0, offset);
  let low = 0;
  let high = metrics.offsets.length - 1;
  while (low < high) {
    const middle = Math.ceil((low + high) / 2);
    if (metrics.offsets[middle]! <= target) low = middle;
    else high = middle - 1;
  }
  return low;
}

function visiblePageRange(
  scrollOffset: number,
  viewportHeight: number,
  metrics: PageMetrics,
  overscan: number,
): { readonly start: number; readonly end: number } {
  const count = metrics.offsets.length;
  if (count === 0) return { start: 0, end: 0 };
  const start = pageAtOffset(metrics, scrollOffset);
  const end = pageAtOffset(
    metrics,
    Math.max(0, scrollOffset) + Math.max(0, viewportHeight),
  );
  return {
    start: Math.max(0, start - overscan),
    end: Math.min(count, end + overscan + 1),
  };
}

function pointerDistance(
  pointers: ReadonlyMap<number, PointerPosition>,
): number {
  const [first, second] = Array.from(pointers.values());
  return first && second
    ? Math.hypot(second.x - first.x, second.y - first.y)
    : 0;
}

function keyCellDelta(
  key: string,
): { readonly row: number; readonly column: number } | undefined {
  if (key === "ArrowDown") return { row: 1, column: 0 };
  if (key === "ArrowUp") return { row: -1, column: 0 };
  if (key === "ArrowRight") return { row: 0, column: 1 };
  if (key === "ArrowLeft") return { row: 0, column: -1 };
  return undefined;
}

function parentTextSpan(node: Node): HTMLElement | null {
  return node instanceof HTMLElement
    ? node.closest<HTMLElement>("[data-start]")
    : (node.parentElement?.closest<HTMLElement>("[data-start]") ?? null);
}

function endpointOffset(span: HTMLElement, node: Node, offset: number): number {
  if (node === span) return offset <= 0 ? 0 : (span.textContent?.length ?? 0);
  return offset;
}

function firstTextNode(span: HTMLElement): Text | null {
  return span.firstChild instanceof Text ? span.firstChild : null;
}

function isDocxTextRun(run: TextRun): run is TextRun & {
  readonly textLayer: "docx";
  readonly font: string;
  readonly fontSize: number;
  readonly coordinateWidth: number;
  readonly coordinateHeight: number;
} {
  return (
    run.textLayer === "docx" &&
    typeof run.font === "string" &&
    typeof run.fontSize === "number" &&
    Number.isFinite(run.fontSize) &&
    typeof run.coordinateWidth === "number" &&
    Number.isFinite(run.coordinateWidth) &&
    run.coordinateWidth > 0 &&
    typeof run.coordinateHeight === "number" &&
    Number.isFinite(run.coordinateHeight) &&
    run.coordinateHeight > 0
  );
}

function isPdfTextRun(run: TextRun): run is TextRun & {
  readonly textLayer: "pdf";
  readonly font: string;
  readonly fontSize: number;
  readonly coordinateWidth: number;
  readonly coordinateHeight: number;
} {
  return (
    run.textLayer === "pdf" &&
    typeof run.font === "string" &&
    typeof run.fontSize === "number" &&
    Number.isFinite(run.fontSize) &&
    typeof run.coordinateWidth === "number" &&
    Number.isFinite(run.coordinateWidth) &&
    run.coordinateWidth > 0 &&
    typeof run.coordinateHeight === "number" &&
    Number.isFinite(run.coordinateHeight) &&
    run.coordinateHeight > 0
  );
}

function buildPdfTextLayers(
  textLayer: HTMLDivElement,
  highlightLayer: HTMLDivElement,
  pageIndex: number,
  runs: readonly (TextRun & {
    readonly font: string;
    readonly fontSize: number;
  })[],
  matches: readonly SearchMatch[],
): void {
  const measureForFont = textMeasureFactory();
  for (const run of runs) {
    const start = run.logicalStart ?? 0;
    const end = run.logicalEnd ?? start + run.text.length;
    const measured = measureForFont(run.font)(run.text);
    const scaleX = measured > 0 ? run.width / measured : 1;
    const span = document.createElement("span");
    span.textContent = run.text;
    span.dataset.pageIndex = String(pageIndex);
    span.dataset.start = String(start);
    span.dataset.end = String(end);
    Object.assign(span.style, {
      position: "absolute",
      left: `${run.x}px`,
      top: `${run.y}px`,
      color: "transparent",
      whiteSpace: "pre",
      lineHeight: "1",
      font: run.font,
      direction: run.direction ?? "ltr",
      transform: `${run.transform ?? ""} scaleX(${scaleX})`.trim(),
      transformOrigin: "top left",
    });
    textLayer.append(span);
    if (matches.some((match) => match.start < end && match.end > start)) {
      const highlight = document.createElement("div");
      Object.assign(highlight.style, {
        position: "absolute",
        left: `${run.x}px`,
        top: `${run.y}px`,
        width: `${Math.max(1, run.width)}px`,
        height: `${Math.max(1, run.height)}px`,
        background: "var(--zrimo-highlight, rgb(255 215 0 / 45%))",
        pointerEvents: "none",
        transform: run.transform,
        transformOrigin: run.transform ? "top left" : undefined,
      });
      highlightLayer.append(highlight);
    }
  }
}

function toDocxTextRunInfo(
  run: TextRun & {
    readonly font: string;
    readonly fontSize: number;
  },
): DocxTextRunInfo {
  return {
    text: run.text,
    x: run.x,
    y: run.y,
    w: run.width,
    h: run.height,
    font: run.font,
    fontSize: run.fontSize,
    ...(run.letterSpacingPx === undefined
      ? {}
      : { letterSpacingPx: run.letterSpacingPx }),
    ...(run.transform === undefined ? {} : { transform: run.transform }),
    ...(run.eastAsianVert === undefined
      ? {}
      : { eastAsianVert: run.eastAsianVert }),
    ...(run.hyperlink === undefined ? {} : { hyperlink: run.hyperlink }),
  };
}

function toDocxHighlightMatches(
  runs: readonly TextRun[],
  matches: readonly SearchMatch[],
): DocxHighlightMatch[] {
  return matches.flatMap((match) => {
    const slices: { runIndex: number; start: number; end: number }[] = [];
    let offset = 0;
    runs.forEach((run, runIndex) => {
      const runStart = run.logicalStart ?? offset;
      const runEnd = run.logicalEnd ?? runStart + run.text.length;
      offset = runEnd;
      const start = Math.max(match.start, runStart);
      const end = Math.min(match.end, runEnd);
      if (start < end)
        slices.push({
          runIndex,
          start: start - runStart,
          end: end - runStart,
        });
    });
    return slices.length > 0 ? [{ slices, active: false }] : [];
  });
}

function annotateTextSpans(
  layer: HTMLDivElement,
  pageIndex: number,
  runs: readonly TextRun[],
): void {
  const spans = Array.from(layer.children).filter(
    (node): node is HTMLElement => node instanceof HTMLElement,
  );
  let offset = 0;
  runs.forEach((run, index) => {
    const span = spans[index];
    if (!span) return;
    const start = run.logicalStart ?? offset;
    const end = run.logicalEnd ?? start + run.text.length;
    offset = end;
    span.dataset.pageIndex = String(pageIndex);
    span.dataset.start = String(start);
    span.dataset.end = String(end);
    if (run.row !== undefined) span.dataset.row = String(run.row);
    if (run.column !== undefined) span.dataset.column = String(run.column);
  });
}

function scaleOverlay(
  layer: HTMLDivElement,
  width: number,
  height: number,
  zoom: number,
): void {
  Object.assign(layer.style, {
    inset: "auto",
    left: "0",
    top: "0",
    width: `${width}px`,
    height: `${height}px`,
    transform: `scale(${zoom})`,
    transformOrigin: "top left",
  });
}

function resetOverlay(layer: HTMLDivElement): void {
  Object.assign(layer.style, {
    inset: "0",
    width: "auto",
    height: "auto",
    transform: "none",
    transformOrigin: "top left",
  });
}

function textMeasureFactory(): (font: string) => (text: string) => number {
  const canvas = document.createElement("canvas");
  const context = canvas.getContext("2d");
  return (font) => {
    if (context) context.font = font;
    return (text) => context?.measureText(text).width ?? 0;
  };
}
