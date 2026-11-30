import { Paginator, RebalanceOptions } from "../pagination/Paginator";
import { CaretManager } from "../pagination/CaretManager";
import { MANUAL_PAGE_BREAK_ATTR } from "../pagination/PaginatorDom";
import { separateParagraphFlow } from "../pagination/FlowIdentity";
import {
  CLEAR_PARAGRAPH_STYLE_VALUE,
  Toolbar,
} from "../ui/Toolbar";
import {
  fetchHtmlFromFileField,
  isFileFieldEmpty,
  saveHtmlToFileField,
} from "../services/dataverse/fileApi";
import {
  fetchParagraphStyleCatalog,
  ParagraphFontFaceDefinition,
  ParagraphStyleCatalog,
  ParagraphStyleDefinition,
  ParagraphStyleTableConfig,
} from "../services/dataverse/styleApi";
import { fetchDynamicDocumentHeaderHtml } from "../services/dataverse/dynamicHeaderApi";
import {
  fetchRuntimeHeaderLogoSrc,
  RuntimeHeaderLogoTableConfig,
} from "../services/dataverse/runtimeHeaderLogoApi";
import {
  applyPageSetup,
  DEFAULT_PAGE_SETUP,
  normalizePageSetup,
  PageSetup,
} from "../pagination/PageGeometry";
import { BlankLineController } from "../controllers/BlankLineController";
import { DocumentSerializer } from "../services/DocumentSerializer";
import { PasteController } from "../controllers/PasteController";
import { AssetLayoutManager } from "../services/AssetLayoutManager";
import { EditorDiagnosticsController } from "../controllers/EditorDiagnosticsController";
import { EditorLayoutService } from "../services/EditorLayoutService";
import { PrintHtmlExportService } from "../services/PrintHtmlExportService";
import { EditorHistoryController } from "../controllers/EditorHistoryController";
import { captureHistoryView, restoreHistoryView, HistoryViewState } from "../controllers/HistoryViewState";
import { ImageResizeController } from "../controllers/ImageResizeController";
import { PageBackspaceController } from "../controllers/PageBackspaceController";
import { ParagraphStyleManager } from "../services/ParagraphStyleManager";
import { StyleSelectionTracker } from "../controllers/StyleSelectionTracker";
import { TableDomIntegrityController } from "../controllers/TableDomIntegrityController";
import { TableColumnResizeController } from "../controllers/TableColumnResizeController";
import { TableCommandController } from "../controllers/TableCommandController";
import { TableSelectionController } from "../controllers/TableSelectionController";
import { EDITOR_ROOT_CLASS } from "../dom/EditorCssScope";
// import { ListCommandController } from "../controllers/ListCommandController";
import {
  TextCase,
  TextSelectionFormatter,
} from "../controllers/TextSelectionFormatter";
import { SelectionFormattingResolver } from "../controllers/SelectionFormattingResolver";
import { DocumentSelection, DocumentSelectionSnapshot } from "../selection/DocumentSelection";
import { EditorViewController } from "../ui/EditorViewController";
import { DocumentSearch } from "../ui/DocumentSearch";
import { SymbolPicker } from "../ui/SymbolPicker";
import { RuntimePageHeaderRenderer } from "../ui/RuntimePageHeaderRenderer";
import {
  hweDebugLog,
  hweDebugStart,
  installHweDebugGlobals,
} from "../debug/DebugLogger";

type PcfContext = ComponentFramework.Context<IInputs>;
type RuntimeParameters = Record<string, { raw?: string | null }>;
type StatusType = "success" | "error" | "saving" | "";
type SymbolInsertionView = {
  selection: DocumentSelectionSnapshot;
  history: HistoryViewState;
  paginationVersion: number;
};
type QueuedRebalance = Required<Omit<RebalanceOptions, "affectedThroughPage">> & {
  affectedThroughPage?: HTMLElement;
  page: HTMLElement;
  pullFromNextPages: boolean;
};

const DEFAULT_STYLE_TABLE_CONFIG: ParagraphStyleTableConfig = {
  entitySetName: "ays_parametrocsses",
  classField: "ays_nombre",
  cssField: "ays_contenido",
  stateField: "statecode",
  dropdownField: "ays_mostrarendesplegable_sn",
  documentTypeField: "ays_tipodoc_opt",
  documentTypeDropdownValue: "864480000",
  typeField: "ays_tipo_opt",
  styleTypeValue: "864480000",
  fontTypeValue: "864480001",
};
const DEFAULT_ENTITY_NAME = "ays_versionanuncios";
const DEFAULT_FIELD_NAME = "ays_archivoanuncio";
const DEFAULT_PRINT_HTML_FIELD_NAME = "ays_archivoanuncio2";
const DEFAULT_RUNTIME_HEADER_LOGO_CONFIG: RuntimeHeaderLogoTableConfig = {
  entitySetName: "ays_parametrocsses",
  imageField: "ays_archivoimagen",
  idField: "ays_parametrocssid",
  nameField: "ays_nombre",
};
const DEFAULT_MODEL_DRIVEN_EDITOR_HEIGHT_PX = 900;
const API_HEADER_ATTR = "data-hwe-api-header";
const API_HEADER_SOURCE_ATTR = "data-hwe-api-header-source";
const API_HEADER_SOURCE = "ays_GenerarCabeceraAnuncio";
const API_HEADER_SELECTOR = `[${API_HEADER_ATTR}='true']`;
const LEGACY_DYNAMIC_HEADER_SELECTOR = "[data-hwe-dynamic-header='true']";
const MANAGED_HEADER_SELECTOR = `${API_HEADER_SELECTOR}, ${LEGACY_DYNAMIC_HEADER_SELECTOR}`;
const DEFAULT_RUNTIME_HEADER_LOGO_NAME_VALUE = "Logo anuncio";
const SYMBOL_INSERTION_POSITION_MESSAGE = "Coloca el cursor en el documento para insertar un símbolo.";
export interface EditorComponentOptions {
  initialHtml?: string;
  loadHtml?: () => Promise<string> | string;
  paragraphStyles?: ParagraphStyleDefinition[];
  paragraphFonts?: ParagraphFontFaceDefinition[];
  paragraphStyleCatalog?: ParagraphStyleCatalog;
  runtimeHeaderLogoSrc?: string;
  onDirtyChanged?: (dirty: boolean) => void;
  onRequestFullScreen?: () => void;
}

export class EditorComponent {
  private readonly container: HTMLElement;
  private readonly options: EditorComponentOptions;
  private readonly isPcfHost: boolean;

  private root!: HTMLElement;
  private editorHeader!: HTMLElement;
  private workspace!: HTMLElement;
  private statusMsg!: HTMLElement;
  private pageCountEl!: HTMLElement;
  private loadingOverlay!: HTMLElement;
  private loadingOperations = 0;

  private pages: HTMLElement[] = [];
  private paginator!: Paginator;
  private toolbar!: Toolbar;
  private symbolPicker?: SymbolPicker;
  private symbolToolbarView: SymbolInsertionView | null = null;
  private paginationVersion = 0;
  private readonly blankLineController = new BlankLineController();
  private readonly documentSerializer = new DocumentSerializer();
  private readonly printHtmlExportService = new PrintHtmlExportService(this.documentSerializer);
  private readonly assetLayoutManager = new AssetLayoutManager();
  private readonly pasteController = new PasteController();
  private readonly layoutService = new EditorLayoutService();
  private readonly documentSelection = new DocumentSelection(() => this.workspace);
  private readonly textSelectionFormatter = new TextSelectionFormatter(() => this.root, this.documentSelection);
  private readonly historyController = new EditorHistoryController<HistoryViewState>({
    maxStates: 10,
    collectSnapshot: () => this.collectHistoryHtml(),
    collectViewState: () => captureHistoryView(this.workspace),
    restoreSnapshot: (snapshot, viewState) => this.restoreHistorySnapshot(snapshot, viewState),
    onRestored: () => {
      this.updateToolbarSelectionState();
      this.updateDirtyState(this.collectHtml());
    },
    onAvailabilityChanged: (canUndo, canRedo) => {
      this.toolbar?.setHistoryAvailability(canUndo, canRedo);
    },
  });
  private readonly tableDomIntegrityController = new TableDomIntegrityController();
  private readonly runtimePageHeaderRenderer = new RuntimePageHeaderRenderer();
  private imageResizeController!: ImageResizeController;
  private readonly pageBackspaceController = new PageBackspaceController();
  private readonly handleWorkspacePointerUp = (): void => {
    this.isDraggingSelection = false;
    this.handleSelectionChange();
    if (this.pendingRebalance && !this.isComposing) {
      const pending = this.pendingRebalance;
      this.scheduleRebalance(pending.page, pending.pullFromNextPages, pending);
    }
  };
  private diagnosticsController!: EditorDiagnosticsController;
  private paragraphStyleManager!: ParagraphStyleManager;
  private keepWithNextStyleClasses = new Set<string>();
  private styleSelectionTracker!: StyleSelectionTracker;
  private selectionFormattingResolver!: SelectionFormattingResolver;
  private tableColumnResizeController!: TableColumnResizeController;
  private tableCommandController!: TableCommandController;
  private tableSelectionController!: TableSelectionController;
  // private listCommandController!: ListCommandController;
  private viewController!: EditorViewController;
  private documentSearch!: DocumentSearch;
  private pageSetup: PageSetup = DEFAULT_PAGE_SETUP;
  private allocatedWidth?: number;
  private allocatedHeight?: number;
  private deferredRenderHtml: string | null = null;
  private deferredRenderFrame: number | undefined;
  private resizeObserver: ResizeObserver | null = null;
  private imageHydrationRun = 0;

  private readonly baseUrl: string;
  private readonly entityName: string;
  private readonly entityId: string;
  private readonly fieldName: string;
  private readonly printHtmlFieldName: string | undefined;
  private readonly styleTableConfig: ParagraphStyleTableConfig;
  private readonly runtimeHeaderLogoConfig: RuntimeHeaderLogoTableConfig;
  private runtimeHeaderLogoSrc = "";
  private dynamicHeaderHtml = "";
  private dynamicHeaderLoaded = false;
  private currentFileName = "content.html";
  private lastSavedHtml: string | null = null;
  private isSaving = false;

  private rebalanceFrame: number | undefined;
  private pendingRebalance: QueuedRebalance | null = null;
  private readonly pagesNeedingPull = new WeakSet<HTMLElement>();
  private readonly pendingInputTypes = new WeakMap<HTMLElement, string>();
  private selectionFrame: number | undefined;
  private readonly handleSelectionChange = (): void => {
    const selection = window.getSelection();
    if (!selection?.anchorNode || !selection.focusNode ||
        !this.workspace.contains(selection.anchorNode) || !this.workspace.contains(selection.focusNode)) return;
    this.styleSelectionTracker.rememberTextSelection(false);
    if (this.isDraggingSelection || this.selectionFrame !== undefined) return;
    this.selectionFrame = window.requestAnimationFrame(() => {
      this.selectionFrame = undefined;
      if (!this.isDraggingSelection) this.updateToolbarSelectionState();
    });
  };
  private isComposing = false;
  private isDraggingSelection = false;
  private dragSource: ReturnType<DocumentSelection["readSelection"]> = null;

  constructor(container: HTMLElement, context?: PcfContext, options: EditorComponentOptions = {}) {
    this.container = container;
    this.options = options;
    this.isPcfHost = context !== undefined;

    const runtime = (context ?? {}) as unknown as {
      page?: { getClientUrl?: () => string; entityId?: string };
      mode?: { contextInfo?: { entityId?: string; entityTypeName?: string } };
      parameters?: RuntimeParameters;
    };

    this.baseUrl = this.getClientUrl(runtime);
    this.entityId = this.cleanGuid(
      runtime.page?.entityId ?? runtime.mode?.contextInfo?.entityId ?? ""
    );
    this.entityName =
      this.getParameterValue(runtime.parameters, "entityName") ?? DEFAULT_ENTITY_NAME;
    this.fieldName =
      this.getParameterValue(runtime.parameters, "fieldName") ?? DEFAULT_FIELD_NAME;
    this.printHtmlFieldName =
      this.getParameterValue(runtime.parameters, "printHtmlFieldName") ??
      DEFAULT_PRINT_HTML_FIELD_NAME;

    this.styleTableConfig = this.resolveStyleTableConfig(runtime.parameters);
    this.runtimeHeaderLogoConfig = this.resolveRuntimeHeaderLogoConfig(runtime.parameters);
  }

  // Construye los parametros Dataverse de la tabla de estilos y del logo desde PCF o defaults.
  private resolveStyleTableConfig(parameters?: RuntimeParameters): ParagraphStyleTableConfig {
    return {
      entitySetName:
        this.getParameterValue(parameters, "styleEntitySetName") ??
        DEFAULT_STYLE_TABLE_CONFIG.entitySetName,
      classField:
        this.getParameterValue(parameters, "styleClassField") ??
        DEFAULT_STYLE_TABLE_CONFIG.classField,
      cssField:
        this.getParameterValue(parameters, "styleCssField") ??
        DEFAULT_STYLE_TABLE_CONFIG.cssField,
      stateField:
        this.getParameterValue(parameters, "styleStateField") ??
        DEFAULT_STYLE_TABLE_CONFIG.stateField,
      dropdownField:
        this.getParameterValue(parameters, "styleDropdownField") ??
        DEFAULT_STYLE_TABLE_CONFIG.dropdownField,
      documentTypeField:
        this.getParameterValue(parameters, "styleDocumentTypeField") ??
        DEFAULT_STYLE_TABLE_CONFIG.documentTypeField,
      documentTypeDropdownValue:
        this.getParameterValue(parameters, "styleDocumentTypeDropdownValue") ??
        DEFAULT_STYLE_TABLE_CONFIG.documentTypeDropdownValue,
      typeField:
        this.getParameterValue(parameters, "styleTypeField") ??
        DEFAULT_STYLE_TABLE_CONFIG.typeField,
      styleTypeValue:
        this.getParameterValue(parameters, "styleTypeStyleValue") ??
        DEFAULT_STYLE_TABLE_CONFIG.styleTypeValue,
      fontTypeValue:
        this.getParameterValue(parameters, "styleTypeFontValue") ??
        DEFAULT_STYLE_TABLE_CONFIG.fontTypeValue,
    };
  }

  private resolveRuntimeHeaderLogoConfig(parameters?: RuntimeParameters): RuntimeHeaderLogoTableConfig {
    return {
      entitySetName:
        this.getParameterValue(parameters, "runtimeHeaderLogoEntitySetName") ??
        DEFAULT_RUNTIME_HEADER_LOGO_CONFIG.entitySetName,
      imageField:
        this.getParameterValue(parameters, "runtimeHeaderLogoImageField") ??
        DEFAULT_RUNTIME_HEADER_LOGO_CONFIG.imageField,
      idField:
        this.getParameterValue(parameters, "runtimeHeaderLogoIdField") ??
        DEFAULT_RUNTIME_HEADER_LOGO_CONFIG.idField,
      nameField:
        this.getParameterValue(parameters, "runtimeHeaderLogoNameField") ??
        DEFAULT_RUNTIME_HEADER_LOGO_CONFIG.nameField,
      nameValue:
        this.getParameterValue(parameters, "runtimeHeaderLogoNameValue") ??
        DEFAULT_RUNTIME_HEADER_LOGO_NAME_VALUE,
    };
  }

  async init(): Promise<void> {
    this.buildShell();

    await this.withDocumentLoading(async () => {
      this.paginator = new Paginator(
        (html?: string) => this.createPageElement(html),
        (pages: HTMLElement[]) => this.onPagesChanged(pages),
        (page: HTMLElement, afterPage: HTMLElement | null) =>
          this.attachPageForMeasurement(page, afterPage)
      );

      await Promise.all([
        this.loadParagraphStyles(),
        this.loadDynamicHeader(),
        this.loadRuntimeHeaderLogo(),
      ]);

      const loaded = await this.loadContent();

      if (!loaded) {
        // El documento vacío de error no es una copia válida del archivo guardado.
        this.options.onDirtyChanged?.(true);
        return;
      }

      this.lastSavedHtml = this.documentSerializer.normalizeHtmlForDirtyCheck(this.collectHtml());
      // Publicar también el estado inicial para reemplazar un Sí de otra sesión.
      this.options.onDirtyChanged?.(false);
    });
  }

  private async withDocumentLoading(action: () => Promise<void>): Promise<void> {
    this.loadingOperations++;
    this.updateLoadingState();
    try {
      // Dejar que el navegador pinte la pantalla antes de procesar el HTML.
      await this.waitForLoadingPaint();
      await action();
    } catch (error) {
      this.deferredRenderHtml = null;
      this.setStatus(`Error al cargar: ${(error as Error).message}`, "error");
      throw error;
    } finally {
      this.loadingOperations--;
      this.updateLoadingState();
    }
  }

  private updateLoadingState(): void {
    const loading = this.loadingOperations > 0 || this.deferredRenderHtml !== null;
    this.root.inert = loading;
    this.root.setAttribute("aria-busy", String(loading));
    this.loadingOverlay.hidden = !loading;
  }

  private waitForLoadingPaint(): Promise<void> {
    return new Promise((resolve) => {
      window.requestAnimationFrame(() => window.requestAnimationFrame(() => resolve()));
    });
  }

  private buildShell(): void {
    this.container.innerHTML = "";
    this.container.style.cssText =
      "width:100%;height:100%;min-height:0;overflow:hidden;display:flex;flex-direction:column;position:relative;isolation:isolate;";
    this.applyAllocatedSize();

    this.root = document.createElement("div");
    this.root.className = EDITOR_ROOT_CLASS;
    this.applyCurrentPageSetup();
    installHweDebugGlobals(() => this.root ?? null);
    hweDebugLog("editor.buildShell", {
      allocatedHeight: this.allocatedHeight,
      allocatedWidth: this.allocatedWidth,
    });

    this.editorHeader = document.createElement("div");
    this.editorHeader.className = "hwe-editor-header";
    this.root.appendChild(this.editorHeader);
    this.tableCommandController = new TableCommandController({
      rootProvider: () => this.root,
      getActiveEditable: () => this.getActiveEditable(),
      getEditableForPageIndex: (pageIndex) => this.getEditableForPageIndex(pageIndex),
      markEdited: (element) => this.markEditedAndRebalance(element),
    });
    this.tableCommandController.start();
    this.tableColumnResizeController = new TableColumnResizeController({
      onColumnsChanged: (table) => this.markTableColumnsChanged(table),
      rootProvider: () => this.root ?? null,
    });
    this.tableSelectionController = new TableSelectionController({
      rootProvider: () => this.root ?? null,
      onTableChanged: (table) => this.markTableTextFormattingChanged(table),
      onBeforeTableDelete: () => this.historyController.recordNow(),
      onTableDeleted: (page) => this.markEditedAndRebalance(page, true),
    });
    // Control de listas desactivado; se conserva para poder recuperarlo.
    // this.listCommandController = new ListCommandController({
    //   rootProvider: () => this.root ?? null,
    //   getActiveEditable: () => this.getActiveEditable(),
    //   onListChanged: (element) => this.markEditedAndRebalance(element),
    // });
    this.viewController = new EditorViewController(this.editorHeader);

    this.symbolPicker = new SymbolPicker(() => this.prepareSymbolInsertion());
    this.toolbar = new Toolbar({
      symbolControl: this.symbolPicker.build(),
      onUndo: () => this.historyController.undo(),
      onRedo: () => this.historyController.redo(),
      // onToggleUnorderedList: () => this.listCommandController.toggleUnorderedList(),
      // onToggleOrderedList: () => this.listCommandController.toggleOrderedList(),
      onInsertTable: () => this.tableCommandController.insertTable(),
      onInsertRowAfter: () => this.tableCommandController.insertTableRowAfter(),
      onDeleteRow: () => this.tableCommandController.deleteTableRow(),
      onInsertPageBreak: () => this.insertManualPageBreak(),
      onApplyParagraphStyle: (className) => this.applyParagraphStyle(className),
      onApplyTextCase: (textCase) => this.applySelectedTextCase(textCase),
      onApplyFontSize: (fontSize) => this.applyFontSize(fontSize),
      onRequestFullScreen: this.options.onRequestFullScreen,
      onGoToPage: (pageNumber) => this.goToPage(pageNumber),
      onZoom: (delta) => {
        const current = parseFloat(getComputedStyle(this.root).getPropertyValue("--hwe-page-view-zoom")) || 1;
        const zoom = Math.max(0.5, Math.min(2.5, current + delta));
        this.root.style.setProperty("--hwe-page-view-zoom", zoom.toFixed(2));
        this.imageResizeController.refresh();
        this.tableSelectionController.refresh();
      },
      onCommand: (command, value) => {
        const selection = this.documentSelection.readSelection();
        if (selection && !selection.collapsed) return this.applyTextFormattingCommand(command, value);
        return this.tableSelectionController.handleToolbarCommand(command) ||
          (this.imageResizeController?.handleToolbarCommand(command) ?? false) ||
          this.applyTextFormattingCommand(command, value);
      },
    });
    const toolbarEl = this.toolbar.build();
    toolbarEl.addEventListener("mousedown", (event) => {
      this.historyController.rememberViewState();
      if ((event.target as Element | null)?.closest("button")) event.preventDefault();
    }, true);
    toolbarEl.addEventListener("change", () => this.historyController.rememberViewState(), true);
    this.toolbar.getSaveButton().addEventListener("click", () => void this.save());
    this.editorHeader.appendChild(toolbarEl);
    this.paragraphStyleManager = new ParagraphStyleManager(() => this.root, this.toolbar);
    this.styleSelectionTracker = new StyleSelectionTracker(
      () => this.root,
      () => this.getActiveEditable(),
      this.documentSelection,
      { capture: captureHistoryView, restore: restoreHistoryView }
    );
    this.selectionFormattingResolver = new SelectionFormattingResolver({
      rootProvider: () => this.root,
      isParagraphStyleClass: (className) => this.paragraphStyleManager.hasClass(className),
      documentSelection: this.documentSelection,
    });
    this.diagnosticsController = new EditorDiagnosticsController(
      () => this.root ?? null,
      (message, type) => this.setStatus(message, type)
    );
    document.addEventListener("selectionchange", this.handleSelectionChange);

    this.viewController.build();

    this.workspace = document.createElement("div");
    this.workspace.className = "hwe-workspace";
    this.workspace.contentEditable = "true";
    this.workspace.spellcheck = false;
    this.workspace.setAttribute("role", "textbox");
    this.workspace.setAttribute("aria-multiline", "true");
    this.workspace.addEventListener("focusout", (event) => {
      const next = event.relatedTarget;
      if (next instanceof Node && this.editorHeader.contains(next)) {
        this.symbolToolbarView = this.captureSymbolInsertionView();
      }
    });
    this.editorHeader.addEventListener("focusout", (event) => {
      const next = event.relatedTarget;
      if (!(next instanceof Node) || !this.editorHeader.contains(next)) this.symbolToolbarView = null;
    });
    this.installWorkspaceEditListeners();
    this.root.appendChild(this.workspace);
    this.documentSearch = new DocumentSearch(
      this.workspace,
      () => this.historyController.recordNow(),
      (page, forceRebalance) => this.markEditedAndRebalance(page, forceRebalance)
    );
    this.editorHeader.appendChild(this.documentSearch.build());
    this.imageResizeController = new ImageResizeController({
      rootProvider: () => this.root ?? null,
      onImageChanged: (image) => this.markImageEdited(image),
    });
    this.imageResizeController.start();
    this.tableColumnResizeController.start();
    this.tableSelectionController.start();

    this.updateViewTabs();

    const statusBar = document.createElement("div");
    statusBar.className = "hwe-statusbar";

    this.pageCountEl = document.createElement("span");
    this.pageCountEl.textContent = "Paginas: 0";
    statusBar.appendChild(this.pageCountEl);

    this.statusMsg = document.createElement("span");
    this.statusMsg.className = "hwe-status-msg";
    this.statusMsg.setAttribute("role", "status");
    statusBar.appendChild(this.statusMsg);

    statusBar.appendChild(this.diagnosticsController.makeButton());

    this.root.appendChild(statusBar);
    this.container.appendChild(this.root);
    // Fuera de la raíz inert para que el lector de pantalla anuncie la carga.
    this.loadingOverlay = document.createElement("div");
    this.loadingOverlay.className = "hwe-loading-overlay";
    this.loadingOverlay.hidden = true;
    this.loadingOverlay.setAttribute("role", "status");
    this.loadingOverlay.setAttribute("aria-live", "polite");
    this.loadingOverlay.setAttribute("aria-atomic", "true");
    this.loadingOverlay.innerHTML = `
      <div class="hwe-loading-content">
        <span class="hwe-loading-spinner" aria-hidden="true"></span>
        <p class="hwe-loading-title">Preparando el documento</p>
        <p class="hwe-loading-description">Espera un momento mientras se carga el contenido y se ajustan las páginas.</p>
      </div>
    `;
    this.container.appendChild(this.loadingOverlay);
    this.diagnosticsController.start();

    if (typeof ResizeObserver !== "undefined") {
      this.resizeObserver = new ResizeObserver(() => this.renderDeferredWhenVisible());
      this.resizeObserver.observe(this.container);
    }
  }

  private updateViewTabs(): void {
    this.viewController.update(this.workspace);
  }

  private setPageSetup(setup: Partial<PageSetup> | PageSetup): void {
    this.pageSetup = normalizePageSetup(setup);
    this.applyCurrentPageSetup();
  }

  private applyCurrentPageSetup(): void {
    if (this.root) applyPageSetup(this.root, this.pageSetup);
  }

  private getClientUrl(runtime: {
    page?: { getClientUrl?: () => string };
  }): string {
    const pageClientUrl = runtime.page?.getClientUrl?.();
    if (pageClientUrl) return pageClientUrl;

    const globalContext = (window as unknown as {
      Xrm?: { Utility?: { getGlobalContext?: () => { getClientUrl?: () => string } } };
    }).Xrm?.Utility?.getGlobalContext?.();

    return globalContext?.getClientUrl?.() ?? "";
  }

  private cleanGuid(value: string): string {
    return value.replace(/[{}]/g, "");
  }

  private getParameterValue(
    parameters: RuntimeParameters | undefined,
    name: string
  ): string | undefined {
    const value = parameters?.[name]?.raw?.trim();
    return value || undefined;
  }

  private async loadParagraphStyles(): Promise<void> {
    try {
      const catalog = this.options.paragraphStyleCatalog
        ? this.options.paragraphStyleCatalog
        : this.options.paragraphStyles
          ? {
              styles: this.options.paragraphStyles,
              fonts: this.options.paragraphFonts ?? [],
            }
        : this.baseUrl
          ? await fetchParagraphStyleCatalog(this.baseUrl, this.styleTableConfig)
          : {
              styles: [],
              fonts: [],
            };

      this.paragraphStyleManager.setCatalog(catalog);
      this.keepWithNextStyleClasses = new Set(catalog.styles.filter((style) => style.keepWithNext === true)
        .map((style) => style.className));
      this.paginator.setKeepWithNextStyles(
        [...this.keepWithNextStyleClasses]
      );
    } catch (error) {
      console.warn("[HtmlWordEditor] paragraph styles:", error);
      this.paragraphStyleManager.setCatalog({ styles: [], fonts: [] });
      this.keepWithNextStyleClasses.clear();
      this.paginator.setKeepWithNextStyles([]);
    }
  }

  private async loadDynamicHeader(): Promise<void> {
    if (!this.shouldLoadDynamicHeader()) {
      this.dynamicHeaderHtml = "";
      this.dynamicHeaderLoaded = false;
      return;
    }

    try {
      this.dynamicHeaderHtml = await this.fetchWrappedDynamicHeaderHtml();
      this.dynamicHeaderLoaded = true;
    } catch (error) {
      console.warn("[HtmlWordEditor] dynamic header fallback:", error);
      this.dynamicHeaderHtml = "";
      this.dynamicHeaderLoaded = false;
    }
  }

  private shouldLoadDynamicHeader(): boolean {
    return Boolean(this.baseUrl && this.entityId);
  }

  private wrapDynamicHeaderHtml(html: string): string {
    if (!html.trim()) return "";
    return `<div ${API_HEADER_ATTR}="true" ${API_HEADER_SOURCE_ATTR}="${API_HEADER_SOURCE}" contenteditable="false">${html}</div>`;
  }

  private async fetchWrappedDynamicHeaderHtml(): Promise<string> {
    const html = await fetchDynamicDocumentHeaderHtml(
      this.baseUrl,
      this.entityId
    );
    return this.wrapDynamicHeaderHtml(html);
  }

  private async loadRuntimeHeaderLogo(): Promise<void> {
    const staticLogoSrc = this.options.runtimeHeaderLogoSrc?.trim();
    if (staticLogoSrc) {
      this.setRuntimeHeaderLogoSrc(staticLogoSrc);
      return;
    }

    if (!this.baseUrl || !this.runtimeHeaderLogoConfig.entitySetName) {
      this.setRuntimeHeaderLogoSrc("");
      return;
    }

    try {
      const logoSrc = await fetchRuntimeHeaderLogoSrc(this.baseUrl, this.runtimeHeaderLogoConfig);
      this.setRuntimeHeaderLogoSrc(logoSrc);
    } catch (error) {
      console.warn("[HtmlWordEditor] runtime BOCM logo fallback:", error);
      this.setRuntimeHeaderLogoSrc("");
    }
  }

  private setRuntimeHeaderLogoSrc(src: string): void {
    if (this.runtimeHeaderLogoSrc === src) return;

    this.revokeRuntimeHeaderLogoSrc();
    this.runtimeHeaderLogoSrc = src;
    this.runtimePageHeaderRenderer.setLogoSrc(src);
    this.pages.forEach((page) => this.runtimePageHeaderRenderer.ensureHeader(page));
  }

  private revokeRuntimeHeaderLogoSrc(): void {
    if (this.runtimeHeaderLogoSrc.startsWith("blob:")) {
      URL.revokeObjectURL(this.runtimeHeaderLogoSrc);
    }
    this.runtimeHeaderLogoSrc = "";
  }

  private async loadContent(): Promise<boolean> {
    this.setStatus("Cargando contenido...", "saving");

    try {
      if (this.options.loadHtml || this.options.initialHtml !== undefined) {
        const html = this.options.loadHtml
          ? await this.options.loadHtml()
          : this.options.initialHtml ?? "<p><br></p>";

        await this.renderAndPaginate(html || "<p><br></p>");
        this.historyController.reset();
        this.setStatus("", "");
        return true;
      }

      if (!this.baseUrl) throw new Error("No se pudo obtener la URL de Dataverse.");
      if (!this.entityId) throw new Error("No se pudo obtener el Id del registro actual.");

      const fileContent = await fetchHtmlFromFileField(
        this.baseUrl,
        this.entityName,
        this.entityId,
        this.fieldName
      );
      this.currentFileName = fileContent.fileName || this.currentFileName;

      await this.renderAndPaginate(fileContent.html || "<p><br></p>");
      this.historyController.reset();
      try {
        await this.ensureInitialPrintHtmlSaved();
        this.historyController.reset();
        this.setStatus("", "");
      } catch (error) {
        this.historyController.reset();
        console.warn("[HtmlWordEditor] initial print HTML save failed:", error);
        this.setStatus(`No se pudo preparar el HTML para PDF: ${(error as Error).message}`, "error");
      }
      return true;
    } catch (err) {
      this.setStatus(`Error al cargar: ${(err as Error).message}`, "error");
      await this.renderAndPaginate("<p><br></p>");
      this.historyController.reset();
      return false;
    }
  }

  private async restoreHistorySnapshot(html: string, viewState?: HistoryViewState): Promise<void> {
    const state = viewState ?? captureHistoryView(this.workspace);
    // El rebalanceo pendiente pertenece a las páginas que vamos a sustituir.
    if (this.rebalanceFrame !== undefined) window.cancelAnimationFrame(this.rebalanceFrame);
    this.rebalanceFrame = undefined;
    this.pendingRebalance = null;
    this.tableSelectionController.clearSelection();
    await this.renderAndPaginate(html);
    restoreHistoryView(this.workspace, state);
    this.styleSelectionTracker.rememberTextSelection();
    this.tableCommandController.rememberSelectedTableRow();
  }

  private async renderAndPaginate(html: string): Promise<void> {
    this.symbolPicker?.close();
    this.symbolToolbarView = null;
    const done = hweDebugStart("editor.renderAndPaginate", {
      htmlLength: html.length,
    });
    const run = ++this.imageHydrationRun;
    this.workspace.innerHTML = "";

    const normalizedDocument = this.documentSerializer.normalizeHtmlForPagination(html);
    this.setPageSetup(normalizedDocument.pageSetup ?? DEFAULT_PAGE_SETUP);
    hweDebugLog("editor.renderAndPaginate.normalized", {
      htmlLength: normalizedDocument.html.length,
      pageSetup: normalizedDocument.pageSetup ?? null,
    });

    this.pages = [this.createPageElement(this.withDynamicHeaderHtml(normalizedDocument.html))];
    this.workspace.appendChild(this.pages[0]);
    this.layoutService.applyOfficialTableWidths(this.workspace);

    this.paginator.setPages(this.pages);
    if (!this.canMeasureLayout()) {
      this.deferredRenderHtml = html;
      this.syncWorkspace();
      this.updatePageCount();
      hweDebugLog("editor.renderAndPaginate.deferred", {
        root: this.root.getBoundingClientRect(),
        workspace: this.workspace.getBoundingClientRect(),
      });
      done({
        deferred: true,
        pages: this.pages.length,
      });
      return;
    }

    this.deferredRenderHtml = null;
    await this.assetLayoutManager.waitForStableLayout(this.workspace);
    if (run !== this.imageHydrationRun || !this.workspace.isConnected) return;

    this.paginator.repaginateAll();
    this.pages = this.paginator.getPages();
    await this.finishInitialPagination();
    if (run !== this.imageHydrationRun || !this.workspace.isConnected) return;
    await this.startDetachedImageHydration();
    done({
      pages: this.pages.length,
    });
  }

  private async finishInitialPagination(): Promise<void> {
    const run = this.imageHydrationRun;
    const unsplittable = new Set<HTMLElement>();
    while (run === this.imageHydrationRun && this.workspace.isConnected) {
      const page = this.pages.find((candidate) => !unsplittable.has(candidate) && this.layoutService.pageOverflows(candidate));
      if (!page) return;
      // Large tables can exhaust the synchronous pagination budget. Finish
      // those batches while loading, rather than leaving the first Enter to
      // paginate thousands of rows. Yield so the loading screen stays responsive.
      await this.waitForLoadingPaint();
      if (run !== this.imageHydrationRun || !this.workspace.isConnected) return;
      const before = page.innerHTML;
      this.paginator.pushOverflowForwardFromPage(page);
      this.pages = this.paginator.getPages();
      if (page.innerHTML === before && this.layoutService.pageOverflows(page)) {
        // An indivisible object/row taller than a page must not trap loading.
        unsplittable.add(page);
      }
    }
  }

  private withDynamicHeaderHtml(html: string): string {
    const container = document.createElement("div");
    container.innerHTML = html || "<p><br></p>";

    if (this.dynamicHeaderLoaded) {
      this.removeExistingDynamicHeaders(container);
    } else {
      this.promoteLegacyDynamicHeaders(container);
    }

    if (this.dynamicHeaderLoaded && this.dynamicHeaderHtml) {
      const header = document.createElement("div");
      header.innerHTML = this.dynamicHeaderHtml;
      Array.from(header.childNodes).forEach((node) => {
        container.insertBefore(node, container.firstChild);
      });
    }

    return container.innerHTML || "<p><br></p>";
  }

  private removeExistingDynamicHeaders(container: HTMLElement): void {
    container.querySelectorAll<HTMLElement>(MANAGED_HEADER_SELECTOR).forEach(
      (element) => element.remove()
    );

    const headerElements = this.getDynamicHeaderElements();
    if (headerElements.length === 0) return;

    let safety = 0;
    while (safety++ < 5 && this.removeLeadingHeaderCopy(container, headerElements)) {
      // Keep removing stale generated headers left by older saves.
    }
  }

  private getDynamicHeaderElements(): HTMLElement[] {
    if (!this.dynamicHeaderHtml) return [];

    const template = document.createElement("div");
    template.innerHTML = this.dynamicHeaderHtml;
    const wrapper = template.querySelector<HTMLElement>(MANAGED_HEADER_SELECTOR);
    const source = wrapper ?? template;

    return Array.from(source.children).filter(
      (child): child is HTMLElement => child instanceof HTMLElement
    );
  }

  private promoteLegacyDynamicHeaders(container: HTMLElement): void {
    container.querySelectorAll<HTMLElement>(LEGACY_DYNAMIC_HEADER_SELECTOR).forEach((element) => {
      element.removeAttribute("data-hwe-dynamic-header");
      element.setAttribute(API_HEADER_ATTR, "true");
      element.setAttribute(API_HEADER_SOURCE_ATTR, API_HEADER_SOURCE);
      element.setAttribute("contenteditable", "false");
    });
  }

  private removeLeadingHeaderCopy(
    container: HTMLElement,
    headerElements: HTMLElement[]
  ): boolean {
    const candidates = Array.from(container.children).filter(
      (child): child is HTMLElement =>
        child instanceof HTMLElement && child.tagName !== "STYLE"
    );
    if (candidates.length < headerElements.length) return false;

    const leadingCandidates = candidates.slice(0, headerElements.length);
    const matches = leadingCandidates.every((candidate, index) =>
      this.looksLikeSameHeaderElement(candidate, headerElements[index])
    );
    if (!matches) return false;

    leadingCandidates.forEach((candidate) => candidate.remove());
    return true;
  }

  private looksLikeSameHeaderElement(candidate: HTMLElement, expected: HTMLElement): boolean {
    if (candidate.tagName !== expected.tagName) return false;

    const candidateClass = this.normalizeClassName(candidate.className);
    const expectedClass = this.normalizeClassName(expected.className);
    if (candidateClass && candidateClass === expectedClass) return true;

    const candidateStyle = this.normalizeHeaderStyle(candidate.getAttribute("style"));
    const expectedStyle = this.normalizeHeaderStyle(expected.getAttribute("style"));
    if (candidateStyle && candidateStyle === expectedStyle) return true;

    const candidateText = (candidate.textContent ?? "").replace(/\s+/g, " ").trim();
    const expectedText = (expected.textContent ?? "").replace(/\s+/g, " ").trim();
    if (candidateText && candidateText === expectedText) return true;

    return (
      this.hasHeaderStructuralMarker(expected) &&
      this.getElementShape(candidate) === this.getElementShape(expected)
    );
  }

  private normalizeClassName(value: string): string {
    return value.split(/\s+/).filter(Boolean).sort().join(" ");
  }

  private normalizeHeaderStyle(value: string | null): string {
    return (value ?? "")
      .replace(/\s+/g, " ")
      .replace(/\s*([:;])\s*/g, "$1")
      .trim()
      .toLowerCase();
  }

  private getElementShape(element: HTMLElement): string {
    const children = Array.from(element.children).filter(
      (child): child is HTMLElement => child instanceof HTMLElement
    );
    const self = [
      element.tagName.toLowerCase(),
      this.normalizeClassName(element.className),
      this.normalizeHeaderStyle(element.getAttribute("style")),
    ].join("|");

    return children.length > 0
      ? `${self}>${children.map((child) => this.getElementShape(child)).join(",")}`
      : self;
  }

  private hasHeaderStructuralMarker(element: HTMLElement): boolean {
    if (this.normalizeClassName(element.className)) return true;
    if (this.normalizeHeaderStyle(element.getAttribute("style"))) return true;

    return Array.from(element.children).some(
      (child) => child instanceof HTMLElement && this.hasHeaderStructuralMarker(child)
    );
  }

  private createPageElement(html?: string): HTMLElement {
    const page = document.createElement("div");
    page.className = "hwe-page";

    const inner = document.createElement("div");
    inner.className = "hwe-page-inner";
    inner.setAttribute("spellcheck", "false");
    inner.innerHTML = html ?? "<p><br></p>";
    this.layoutService.applyOfficialTableWidths(inner);

    inner.addEventListener("keyup", () => {
      this.tableCommandController.rememberSelectedTableRow();
      this.handleSelectionChange();
    });
    inner.addEventListener("click", (event) => {
      this.tableCommandController.rememberTableRowFromEvent(event);
      this.styleSelectionTracker.rememberStyleBlockFromEvent(event);
    });
    inner.addEventListener("mouseup", (event) => {
      this.styleSelectionTracker.rememberStyleBlockFromEvent(event);
      this.tableCommandController.rememberSelectedTableRow();
      this.handleSelectionChange();
    });

    this.runtimePageHeaderRenderer.ensureHeader(page);
    page.appendChild(inner);
    return page;
  }

  private installWorkspaceEditListeners(): void {
    this.workspace.addEventListener("pointerdown", () => {
      this.isDraggingSelection = true;
    });
    document.addEventListener("pointerup", this.handleWorkspacePointerUp);
    document.addEventListener("pointercancel", this.handleWorkspacePointerUp);
    this.workspace.addEventListener("dragstart", () => {
      this.dragSource = this.documentSelection.readSelection();
    });
    this.workspace.addEventListener("dragend", () => {
      this.dragSource = null;
    });
    this.workspace.addEventListener("beforeinput", (event: InputEvent) => {
      const selection = this.documentSelection.readSelection();
      if (selection && !selection.collapsed && !this.documentSelection.isSafeSinglePageRange(selection.range)) {
        if (this.isDeleteInput(event.inputType)) {
          event.preventDefault();
          this.replaceSelectedText(selection.range, "");
          return;
        }
        if (event.inputType === "insertText" && event.data && !/[\r\n]/.test(event.data)) {
          event.preventDefault();
          this.replaceSelectedText(selection.range, event.data);
          return;
        }
        if (event.inputType === "insertLineBreak" || event.inputType === "insertParagraph") {
          event.preventDefault();
          this.replaceSelectedText(selection.range, "", event.inputType);
          return;
        }
      }
      const backwardDelete = ["deleteContentBackward", "deleteWordBackward", "deleteSoftLineBackward", "deleteHardLineBackward"]
        .includes(event.inputType);
      const forwardDelete = ["deleteContentForward", "deleteWordForward", "deleteSoftLineForward", "deleteHardLineForward"]
        .includes(event.inputType);
      const direction: "backward" | "forward" = backwardDelete ? "backward" : "forward";
      if (selection?.collapsed && (backwardDelete || forwardDelete) &&
          this.documentSelection.isAtPageBoundary(selection.range, direction)) {
        event.preventDefault();
        this.historyController.rememberViewState();
        const affected = this.pageBackspaceController.handleBoundaryDelete(direction, selection.range, {
          pages: this.pages,
          onContentChanged: () => undefined,
        });
        if (affected) this.markEditedAndRebalance(affected, true);
        return;
      }
      if (this.shouldBlockUnsafeCrossPageEdit(event.inputType)) {
        event.preventDefault();
        this.setStatus("Esta edición cruza páginas y se ha bloqueado para conservar su estructura.", "error");
        return;
      }
      const page = this.getPageAtSelection() ?? this.getPagesInSelection()[0] ?? null;
      const inner = page?.querySelector<HTMLElement>(".hwe-page-inner");
      if (!page || !inner) return;

      this.historyController.rememberViewState();
      if (selection?.collapsed && event.inputType === "insertParagraph") {
        const point = selection.range.startContainer.nodeType === Node.ELEMENT_NODE
          ? selection.range.startContainer as HTMLElement : selection.range.startContainer.parentElement;
        if (point?.closest("p, h1, h2, h3, h4, h5, h6, blockquote, pre")?.classList.contains("hwe-text-flow-block")) {
          event.preventDefault();
          this.splitParagraphAtSelection(true);
          separateParagraphFlow(this.root);
          this.blankLineController.syncEditableBlankBlocks(inner, true);
          this.scheduleRebalance(page, false, { includePreviousPage: false, compactPages: false, overflowOnly: true });
          this.historyController.scheduleRecord();
          this.updateDirtyState(this.collectHtml());
          return;
        }
      }
      if (this.tableDomIntegrityController.handleBeforeInput(event, inner)) {
        this.markTableDomIntegrityChanged(page, inner);
        return;
      }

      this.pendingInputTypes.set(page, event.inputType);
      if (this.isDeleteInput(event.inputType)) this.pagesNeedingPull.add(page);
    });
    this.workspace.addEventListener("input", (rawEvent) => {
      const event = rawEvent as InputEvent;
      const page = this.getPageAtSelection();
      const inner = page?.querySelector<HTMLElement>(".hwe-page-inner");
      if (!page || !inner) return;

      if (event.inputType === "insertParagraph") separateParagraphFlow(this.root);
      this.updateToolbarSelectionState();

      if (!this.isComposing) {
        const inputType = this.pendingInputTypes.get(page) ?? event.inputType;
        this.pendingInputTypes.delete(page);
        const isEnterInput = this.isEnterInput(inputType);
        const shouldPullFromNextPages =
          this.isDeleteInput(inputType) || this.pagesNeedingPull.has(page);
        this.blankLineController.syncEditableBlankBlocks(inner, isEnterInput);

        if (this.tableDomIntegrityController.normalize(inner)) {
          this.layoutService.applyOfficialTableWidths(page);
        }

        this.pagesNeedingPull.delete(page);
        this.scheduleRebalance(page, shouldPullFromNextPages, {
          includePreviousPage: shouldPullFromNextPages,
          compactPages: shouldPullFromNextPages || !isEnterInput,
          overflowOnly: isEnterInput && !shouldPullFromNextPages,
        });
        this.historyController.scheduleRecord();
      }

      this.updateDirtyState(this.collectHtml());
    });
    this.workspace.addEventListener("compositionstart", () => {
      const selection = this.documentSelection.readSelection();
      if (selection && !selection.collapsed && !this.documentSelection.isSafeSinglePageRange(selection.range)) {
        this.replaceSelectedText(selection.range, "");
      }
      this.isComposing = true;
    });
    this.workspace.addEventListener("compositionend", () => {
      this.isComposing = false;
      const page = this.getPageAtSelection();
      const inner = page?.querySelector<HTMLElement>(".hwe-page-inner");
      if (!page || !inner) return;
      this.blankLineController.syncEditableBlankBlocks(inner, false);
      this.scheduleRebalance(page, false, { includePreviousPage: false });
      this.historyController.scheduleRecord();
      this.updateDirtyState(this.collectHtml());
    });
    this.workspace.addEventListener("copy", (event: ClipboardEvent) => {
      const selection = this.documentSelection.readSelection();
      if (!selection || selection.collapsed || this.documentSelection.isSafeSinglePageRange(selection.range)) return;
      const clipboard = this.documentSelection.getClipboardContent(selection.range);
      if (!clipboard || !event.clipboardData) return;
      event.preventDefault();
      event.clipboardData.setData("text/plain", clipboard.text);
      if (clipboard.html) event.clipboardData.setData("text/html", clipboard.html);
    });
    this.workspace.addEventListener("paste", (event: ClipboardEvent) => {
      const selection = this.documentSelection.readSelection();
      if (selection && !selection.collapsed && !this.documentSelection.isSafeSinglePageRange(selection.range)) {
        const html = event.clipboardData?.getData("text/html") ?? "";
        if (html) {
          event.preventDefault();
          this.historyController.rememberViewState();
          const page = this.documentSelection.replaceSelection(selection.range, "");
          const inner = page?.querySelector<HTMLElement>(".hwe-page-inner");
          if (page && inner) this.onPaste(event, page, true);
          return;
        }
        const text = event.clipboardData?.getData("text/plain") ?? "";
        if (text) {
          event.preventDefault();
          this.replaceSelectedText(selection.range, text);
          return;
        }
      }
      if (this.shouldBlockUnsafeCrossPageEdit("insertFromPaste")) {
        event.preventDefault();
        this.setStatus("Pegar sobre una selección de varias páginas está bloqueado para conservar su estructura.", "error");
        return;
      }
      const page = this.getPageAtSelection() ?? this.getPagesInSelection()[0] ?? null;
      const inner = page?.querySelector<HTMLElement>(".hwe-page-inner");
      if (!page || !inner) return;
      this.historyController.rememberViewState();
      if (this.tableDomIntegrityController.handlePaste(event, inner)) {
        this.markTableDomIntegrityChanged(page, inner);
        return;
      }
      this.onPaste(event, page);
    });
    this.workspace.addEventListener("cut", (event: ClipboardEvent) => {
      const selection = this.documentSelection.readSelection();
      if (selection && !selection.collapsed && !this.documentSelection.isSafeSinglePageRange(selection.range)) {
        if (event.clipboardData && this.documentSelection.isEditableRange(selection.range)) {
          const clipboard = this.documentSelection.getClipboardContent(selection.range);
          if (!clipboard) return;
          event.clipboardData.setData("text/plain", clipboard.text);
          if (clipboard.html) event.clipboardData.setData("text/html", clipboard.html);
          event.preventDefault();
          this.replaceSelectedText(selection.range, "");
          return;
        }
      }
      if (this.shouldBlockUnsafeCrossPageEdit("deleteByCut")) {
        event.preventDefault();
        this.setStatus("Cortar esta selección cruza una estructura protegida y se ha bloqueado.", "error");
      }
    });
    this.workspace.addEventListener("drop", (event: DragEvent) => {
      const page = this.getPageAtPoint(event.clientX, event.clientY) ?? this.getPageAtSelection();
      const inner = page?.querySelector<HTMLElement>(".hwe-page-inner");
      if (!page || !inner) return;
      const targetRange = this.getRangeAtPoint(event.clientX, event.clientY);
      if (!targetRange || !inner.contains(targetRange.startContainer)) {
        event.preventDefault();
        return;
      }
      const source = this.dragSource;
      if (source && !source.collapsed && source.range.comparePoint(targetRange.startContainer, targetRange.startOffset) === 0) {
        event.preventDefault();
        this.dragSource = null;
        return;
      }
      if (source && !source.collapsed) {
        const internal = this.documentSelection.getClipboardContent(source.range);
        const html = internal ? internal.html : event.dataTransfer?.getData("text/html") || "";
        const text = internal ? internal.text : event.dataTransfer?.getData("text/plain") || "";
        event.preventDefault();
        this.historyController.rememberViewState();
        const marker = document.createElement("span");
        marker.setAttribute("data-hwe-paste-marker", "true");
        marker.style.cssText = "display:inline-block;width:0;height:0;overflow:hidden;line-height:0;";
        targetRange.insertNode(marker);
        const dropCaret = document.createRange();
        if (event.dataTransfer?.dropEffect === "move") {
          this.documentSelection.replaceSelection(source.range, "");
        }
        const insertionPage = marker.closest<HTMLElement>(".hwe-page") ?? page;
        dropCaret.setStartBefore(marker);
        dropCaret.collapse(true);
        marker.remove();
        const selection = window.getSelection();
        selection?.removeAllRanges();
        selection?.addRange(dropCaret);
        this.dragSource = null;
        if (html) {
          const pasteEvent = this.createClipboardEventAdapter(event, html, text);
          this.onPaste(pasteEvent, insertionPage, true);
        } else if (text) {
          const affected = this.documentSelection.replaceSelection(dropCaret, text);
          if (affected) this.markEditedAndRebalance(affected, true);
        }
        return;
      }
      this.historyController.rememberViewState();
      if (this.tableDomIntegrityController.handleDrop(event, inner)) {
        this.markTableDomIntegrityChanged(page, inner);
      } else {
        const selection = window.getSelection();
        selection?.removeAllRanges();
        selection?.addRange(targetRange);
      }
    });
    this.workspace.addEventListener("keydown", (event: KeyboardEvent) => this.onPageKeyDown(event));
  }

  private scheduleRebalance(
    page: HTMLElement,
    pullFromNextPages = false,
    options: RebalanceOptions = {}
  ): void {
    this.queueRebalance(page, pullFromNextPages, options);
    if (this.rebalanceFrame !== undefined) return;

    this.rebalanceFrame = window.requestAnimationFrame(() => {
      this.rebalanceFrame = undefined;

      const pending = this.pendingRebalance;
      this.pendingRebalance = null;
      if (!pending || !this.pages.includes(pending.page)) return;
      if (this.isComposing || this.isDraggingSelection) {
        this.pendingRebalance = pending;
        return;
      }

      const pageIndex = this.pages.indexOf(pending.page);
      const regroupText = this.paginator.needsTextRegroup(pending.page);
      // Forward-only edits may rebuild a group, but its new blank line belongs on the edited page.
      const regroupBackwards = regroupText && !pending.overflowOnly;
      const startPageIndex = pending.includePreviousPage || regroupBackwards
        ? Math.max(0, pageIndex - 1) : pageIndex;
      if (
        !pending.force && !regroupText &&
        !this.shouldRebalancePage(pending.page, startPageIndex, pending.pullFromNextPages)
      ) {
        return;
      }
      const done = hweDebugStart("editor.scheduleRebalance.flush", {
        compactPages: pending.compactPages,
        force: pending.force,
        includePreviousPage: pending.includePreviousPage,
        overflowOnly: pending.overflowOnly,
        pageIndex,
        pages: this.pages.length,
        pullFromNextPages: pending.pullFromNextPages,
      });

      const startPage = this.pages[startPageIndex] ?? pending.page;
      const preserveSelection = !this.symbolPicker?.isOpen && !this.symbolToolbarView;
      const activeEditable = preserveSelection ? this.getActiveEditable() : null;
      const activeSelection = preserveSelection ? window.getSelection() : null;
      const selectedViewState = activeSelection && !activeSelection.isCollapsed
        ? captureHistoryView(this.workspace)
        : null;
      const marker = preserveSelection ? CaretManager.createMarker(this.root) : null;
      const caretViewportTop = marker?.getBoundingClientRect().top ?? null;
      if (pending.overflowOnly && !regroupText) {
        const resolved = this.paginator.pushOverflowForwardFromPage(pending.page);
        this.pages = this.paginator.getPages();
        const fallbackPageIndex = Math.max(0, Math.min(pageIndex, this.pages.length - 1));
        const fallbackPage = this.pages[fallbackPageIndex];
        if (resolved) {
          // The paginator has a per-frame budget. Continue at the first page
          // still overflowing instead of leaving the document half reflowed.
          const continuation = this.pages.slice(fallbackPageIndex + 1)
            .find((currentPage) => this.layoutService.pageOverflows(currentPage));
          if (continuation) this.scheduleRebalance(continuation, false, {
            compactPages: false,
            includePreviousPage: false,
            overflowOnly: true,
          });
        }
        if (!resolved && fallbackPage && this.layoutService.pageOverflows(fallbackPage)) {
          hweDebugLog("editor.scheduleRebalance.overflowFallback", {
            fallbackPageIndex,
            pages: this.pages.length,
          });
          window.requestAnimationFrame(() => {
            if (!this.pages.includes(fallbackPage) || !this.layoutService.pageOverflows(fallbackPage)) return;
            this.scheduleRebalance(fallbackPage, false, {
              compactPages: false,
              includePreviousPage: false,
            });
          });
        }
      } else {
        this.paginator.rebalanceFromPage(startPage, {
          includePreviousPage: false,
          compactPages: pending.compactPages || regroupBackwards,
          affectedThroughPage: pending.affectedThroughPage ?? (regroupText ? pending.page : undefined),
        });
      }
      this.pages = this.paginator.getPages();
      this.pages.forEach((currentPage) => {
        const inner = currentPage.querySelector<HTMLElement>(".hwe-page-inner");
        if (inner) this.blankLineController.syncEditableBlankBlocks(inner, false);
      });
      if (preserveSelection) {
        const fallbackEditable = this.getEditableForPageIndex(pageIndex) ?? activeEditable;
        this.restoreCaretViewport(marker, caretViewportTop);
        CaretManager.restoreMarker(marker, fallbackEditable);
        if (selectedViewState?.anchor && selectedViewState.focus) {
          restoreHistoryView(this.workspace, selectedViewState);
        }
      }
      CaretManager.removeMarkers(this.root);
      done({
        pages: this.pages.length,
      });
    });
  }

  private queueRebalance(
    page: HTMLElement,
    pullFromNextPages: boolean,
    options: RebalanceOptions
  ): void {
    const nextRebalance: QueuedRebalance = {
      page,
      pullFromNextPages,
      includePreviousPage: options.includePreviousPage ?? pullFromNextPages,
      compactPages: options.compactPages ?? true,
      force: options.force ?? false,
      overflowOnly: options.overflowOnly ?? false,
      affectedThroughPage: options.affectedThroughPage,
    };

    if (!this.pendingRebalance) {
      this.pendingRebalance = nextRebalance;
      return;
    }

    const currentIndex = this.pages.indexOf(this.pendingRebalance.page);
    const nextIndex = this.pages.indexOf(page);
    const shouldUseNextPage =
      currentIndex === -1 || (nextIndex !== -1 && nextIndex < currentIndex);

    const mergedPullFromNextPages =
      this.pendingRebalance.pullFromNextPages || nextRebalance.pullFromNextPages;

    this.pendingRebalance = {
      page: shouldUseNextPage ? page : this.pendingRebalance.page,
      pullFromNextPages: mergedPullFromNextPages,
      includePreviousPage:
        this.pendingRebalance.includePreviousPage || nextRebalance.includePreviousPage,
      compactPages: mergedPullFromNextPages
        ? true
        : this.pendingRebalance.compactPages && nextRebalance.compactPages,
      force: this.pendingRebalance.force || nextRebalance.force,
      affectedThroughPage: this.pendingRebalance.affectedThroughPage && nextRebalance.affectedThroughPage
        ? this.pages[Math.max(this.pages.indexOf(this.pendingRebalance.affectedThroughPage),
          this.pages.indexOf(nextRebalance.affectedThroughPage))]
        : undefined,
      overflowOnly:
        !mergedPullFromNextPages &&
        this.pendingRebalance.overflowOnly &&
        nextRebalance.overflowOnly,
    };
  }

  private onPagesChanged(pages: HTMLElement[]): void {
    this.paginationVersion++;
    this.pages = pages;
    this.layoutService.applyOfficialTableWidthsToPages(this.pages);
    this.syncWorkspace();
    this.updatePageCount();
  }

  private attachPageForMeasurement(page: HTMLElement, afterPage: HTMLElement | null): void {
    this.layoutService.applyOfficialTableWidths(page);
    if (page.parentElement === this.workspace) return;

    const reference =
      afterPage?.parentElement === this.workspace ? afterPage.nextSibling : null;
    this.workspace.insertBefore(page, reference);
  }

  private async startDetachedImageHydration(): Promise<void> {
    const runId = ++this.imageHydrationRun;
    await this.assetLayoutManager.hydrateDetachedImages(
      this.workspace,
      (id) => this.documentSerializer.getDetachedLargeImageSrc(id),
      async (image) => {
        if (runId !== this.imageHydrationRun) return;

        const page = image.closest<HTMLElement>(".hwe-page");
        if (!page || !this.pages.includes(page)) return;

        this.layoutService.applyOfficialTableWidths(page);
        await this.assetLayoutManager.waitForStableLayout(page);
        if (runId !== this.imageHydrationRun || !this.pages.includes(page)) return;

        this.scheduleRebalance(page, false, {
          compactPages: false,
          includePreviousPage: false,
        });
      }
    );
    // La última imagen puede haber programado un ajuste de páginas para el siguiente frame.
    if (runId === this.imageHydrationRun && this.rebalanceFrame !== undefined) {
      await this.waitForLoadingPaint();
    }
  }

  private syncWorkspace(): void {
    const shouldRestoreScroll = this.shouldPreserveWorkspaceScroll();
    const scrollTop = this.workspace.scrollTop;
    const scrollLeft = this.workspace.scrollLeft;
    const pageSet = new Set(this.pages);

    Array.from(this.workspace.querySelectorAll(".hwe-page")).forEach((page) => {
      if (!pageSet.has(page as HTMLElement)) page.remove();
    });

    this.workspace.querySelectorAll(".hwe-page-divider").forEach((divider) => {
      divider.remove();
    });

    let previousPage: HTMLElement | null = null;

    this.pages.forEach((page, index) => {
      this.runtimePageHeaderRenderer.ensureHeader(page, index + 1);
      if (index === 0) {
        if (this.workspace.firstElementChild !== page) {
          this.workspace.insertBefore(page, this.workspace.firstChild);
        }
      } else {
        if (previousPage && page.previousElementSibling !== previousPage) {
          this.workspace.insertBefore(page, previousPage.nextSibling);
        } else if (!page.parentElement) {
          this.workspace.appendChild(page);
        }

        this.workspace.insertBefore(this.makePageDivider(index + 1), page);
      }

      previousPage = page;
    });

    if (shouldRestoreScroll) {
      this.restoreWorkspaceScroll(scrollTop, scrollLeft);
    }
    this.imageResizeController?.refresh();
  }

  private makePageDivider(pageNumber: number): HTMLElement {
    const divider = document.createElement("div");
    divider.className = "hwe-page-divider";
    divider.setAttribute("contenteditable", "false");

    const label = document.createElement("span");
    label.textContent = `Pagina ${pageNumber}`;
    divider.appendChild(label);

    return divider;
  }

  private onPaste(event: ClipboardEvent, page: HTMLElement, forceHtml = false): void {
    const targetEditable = page.querySelector<HTMLElement>(".hwe-page-inner");
    if (!targetEditable) return;
    const result = this.pasteController.handlePaste(event, page, targetEditable, forceHtml);
    if (!result.handled) return;

    const affectedPage = result.affectedPage ?? page;
    const inner = affectedPage.querySelector<HTMLElement>(".hwe-page-inner");
    if (inner) {
      this.tableDomIntegrityController.normalize(inner);
      this.blankLineController.syncEditableBlankBlocks(inner, false);
    }
    this.layoutService.applyOfficialTableWidths(affectedPage);

    this.updateToolbarSelectionState();
    this.scheduleRebalance(affectedPage, false, {
      compactPages: false,
      includePreviousPage: false,
    });
    this.historyController.recordNow();
    this.updateDirtyState(this.collectHtml());
    void this.assetLayoutManager
      .waitForStableLayout(affectedPage)
      .then(() => {
        this.scheduleRebalance(affectedPage, false, {
          compactPages: false,
          includePreviousPage: false,
        });
      });
  }

  private createClipboardEventAdapter(event: DragEvent, html: string, text: string): ClipboardEvent {
    return {
      clipboardData: {
        getData: (type: string) => type === "text/html" ? html : type === "text/plain" ? text : "",
      },
      preventDefault: () => event.preventDefault(),
    } as unknown as ClipboardEvent;
  }

  private markTableDomIntegrityChanged(page: HTMLElement, inner: HTMLElement): void {
    this.tableDomIntegrityController.normalize(inner);
    this.blankLineController.syncEditableBlankBlocks(inner, false);
    this.layoutService.applyOfficialTableWidths(page);

    this.updateToolbarSelectionState();
    this.scheduleRebalance(page, false, {
      compactPages: false,
      includePreviousPage: false,
    });
    this.historyController.recordNow();
    this.updateDirtyState(this.collectHtml());
  }

  private insertManualPageBreak(): void {
    const editable = this.getActiveEditable();
    const page = editable?.closest<HTMLElement>(".hwe-page") ?? null;
    if (!editable || !page) {
      this.setStatus("Coloca el cursor donde quieres insertar el salto.", "error");
      return;
    }

    const marker = this.createManualPageBreakMarker();
    const caretTarget = this.insertManualPageBreakMarker(marker, editable);
    this.tableDomIntegrityController.normalize(editable);
    this.blankLineController.syncEditableBlankBlocks(editable, false);
    this.layoutService.applyOfficialTableWidths(page);
    this.placeCaretAtStart(caretTarget ?? marker.nextSibling, editable);

    this.updateToolbarSelectionState();
    this.scheduleRebalance(page, false, {
      compactPages: true,
      force: true,
      includePreviousPage: false,
    });
    this.historyController.recordNow();
    this.updateDirtyState(this.collectHtml());
  }

  private createManualPageBreakMarker(): HTMLElement {
    const marker = document.createElement("div");
    marker.className = "hwe-manual-page-break";
    marker.setAttribute(MANUAL_PAGE_BREAK_ATTR, "true");
    marker.setAttribute("aria-hidden", "true");
    return marker;
  }

  private insertManualPageBreakMarker(
    marker: HTMLElement,
    editable: HTMLElement
  ): ChildNode | null {
    const selection = window.getSelection();
    const range =
      selection && selection.rangeCount > 0 ? selection.getRangeAt(0) : null;

    if (!range || !editable.contains(range.commonAncestorContainer)) {
      editable.appendChild(marker);
      return this.ensureEditableBlockAfter(marker);
    }

    const startElement = this.nodeToElement(range.startContainer);
    const table = startElement?.closest<HTMLTableElement>("table");
    if (table && editable.contains(table)) {
      const flowRoot = table.closest<HTMLElement>(".hwe-table-flow-wrapper") ?? table;
      flowRoot.parentNode?.insertBefore(marker, flowRoot.nextSibling);
      return this.ensureEditableBlockAfter(marker);
    }

    const textBlock = startElement?.closest<HTMLElement>(
      "p, h1, h2, h3, h4, h5, h6, blockquote, pre"
    );
    if (textBlock && editable.contains(textBlock) && !textBlock.closest("td, th")) {
      return this.splitTextBlockWithManualBreak(textBlock, range, marker);
    }

    if (range.startContainer === editable) {
      const reference = editable.childNodes[range.startOffset] ?? null;
      editable.insertBefore(marker, reference);
      return this.ensureEditableBlockAfter(marker);
    }

    const flowChild = this.getTopLevelFlowChild(range.startContainer, editable);
    if (flowChild?.parentNode) {
      flowChild.parentNode.insertBefore(marker, flowChild.nextSibling);
      return this.ensureEditableBlockAfter(marker);
    }

    editable.appendChild(marker);
    return this.ensureEditableBlockAfter(marker);
  }

  private splitTextBlockWithManualBreak(
    block: HTMLElement,
    sourceRange: Range,
    marker: HTMLElement
  ): ChildNode | null {
    const parent = block.parentNode;
    if (!parent) return null;

    const range = sourceRange.cloneRange();
    if (!range.collapsed) range.deleteContents();

    const afterRange = range.cloneRange();
    afterRange.setEnd(block, block.childNodes.length);
    const afterContent = afterRange.extractContents();

    parent.insertBefore(marker, block.nextSibling);
    if (this.isVisuallyEmptyBlock(block)) block.innerHTML = "<br>";

    if (this.fragmentHasContent(afterContent)) {
      const afterBlock = block.cloneNode(false) as HTMLElement;
      afterBlock.appendChild(afterContent);
      parent.insertBefore(afterBlock, marker.nextSibling);
      return afterBlock;
    }

    return this.ensureEditableBlockAfter(marker);
  }

  private ensureEditableBlockAfter(marker: HTMLElement): ChildNode | null {
    let next = marker.nextSibling;
    while (next && this.isWhitespaceTextNode(next)) next = next.nextSibling;
    if (next) return next;

    const blank = document.createElement("p");
    blank.setAttribute("data-hwe-user-blank", "true");
    blank.appendChild(document.createElement("br"));
    marker.parentNode?.insertBefore(blank, marker.nextSibling);
    return blank;
  }

  private placeCaretAtStart(node: ChildNode | null, fallbackEditable: HTMLElement): void {
    const selection = window.getSelection();
    if (!selection) return;

    fallbackEditable.focus({ preventScroll: true });
    const range = document.createRange();
    if (!node) {
      range.selectNodeContents(fallbackEditable);
      range.collapse(false);
    } else if (node.nodeType === Node.TEXT_NODE) {
      range.setStart(node, 0);
      range.collapse(true);
    } else {
      range.selectNodeContents(node);
      range.collapse(true);
    }

    selection.removeAllRanges();
    selection.addRange(range);
  }

  private getTopLevelFlowChild(node: Node, editable: HTMLElement): ChildNode | null {
    let current: Node | null =
      node.nodeType === Node.ELEMENT_NODE ? node : node.parentNode;

    while (current?.parentNode && current.parentNode !== editable) {
      current = current.parentNode;
    }

    return current?.parentNode === editable ? (current as ChildNode) : null;
  }

  private nodeToElement(node: Node): HTMLElement | null {
    return node.nodeType === Node.ELEMENT_NODE
      ? (node as HTMLElement)
      : node.parentElement;
  }

  private fragmentHasContent(fragment: DocumentFragment): boolean {
    return Array.from(fragment.childNodes).some((node) => {
      if (node.nodeType === Node.TEXT_NODE) {
        return (node.textContent ?? "").replace(/\u00a0/g, " ").trim() !== "";
      }
      if (node.nodeType !== Node.ELEMENT_NODE) return false;
      const element = node as HTMLElement;
      if (element.tagName === "BR") return false;
      return true;
    });
  }

  private isVisuallyEmptyBlock(block: HTMLElement): boolean {
    const text = (block.textContent ?? "").replace(/\u00a0/g, " ").trim();
    if (text) return false;
    return !block.querySelector("img, table, tr, td, th, video, canvas, svg");
  }

  private isWhitespaceTextNode(node: ChildNode): boolean {
    return (
      node.nodeType === Node.TEXT_NODE &&
      (node.textContent ?? "").replace(/\u00a0/g, " ").trim() === ""
    );
  }

  private applyParagraphStyle(className: string): void {
    const shouldClearStyle = className === CLEAR_PARAGRAPH_STYLE_VALUE;
    if (!shouldClearStyle && !this.paragraphStyleManager.hasClass(className)) return;

    if (this.tableSelectionController.applyParagraphStyle(
      (block) => this.paragraphStyleManager.applyToBlock(block, shouldClearStyle ? null : className),
      () => this.historyController.recordNow()
    )) return;

    this.styleSelectionTracker.restoreTextSelection();
    const blocks = this.styleSelectionTracker.getSelectedStyleBlocks();
    if (blocks.length === 0) {
      this.setStatus("Selecciona un parrafo para aplicar el estilo.", "error");
      return;
    }

    const regroupTitles = this.keepWithNextStyleClasses.has(className) || blocks.some((block) =>
      block.closest("[data-hwe-title-group]") ||
      Array.from(block.classList).some((name) => this.keepWithNextStyleClasses.has(name))
    );
    blocks.forEach((block) => {
      this.paragraphStyleManager.applyToBlock(block, shouldClearStyle ? null : className);
    });

    this.styleSelectionTracker.rememberTextSelection();
    this.markEditedAfterStyleChange(blocks, regroupTitles);
    this.historyController.recordNow();
    this.updateDirtyState(this.collectHtml());
  }

  private applySelectedTextCase(textCase: TextCase): void {
    if (this.tableSelectionController.applyTextCase(
      textCase,
      () => this.historyController.recordNow()
    )) return;

    this.styleSelectionTracker.restoreTextSelection();
    const affectedElements = this.textSelectionFormatter.transformSelectedTextCase(textCase);
    if (affectedElements.length === 0) return;

    this.styleSelectionTracker.rememberTextSelection();
    this.markEditedAfterInlineTextFormatChange(affectedElements);
    this.historyController.recordNow();
    this.updateDirtyState(this.collectHtml());
  }

  private applyFontSize(fontSize: string): void {
    if (this.tableSelectionController.applyFontSize(fontSize)) return;

    this.styleSelectionTracker.restoreTextSelection();
    const affectedElements = this.textSelectionFormatter.applyFontSize(fontSize);
    if (affectedElements.length === 0) return;

    this.styleSelectionTracker.rememberTextSelection();
    this.markEditedAfterInlineTextFormatChange(affectedElements);
    this.historyController.recordNow();
    this.updateDirtyState(this.collectHtml());
  }

  private markEditedAfterInlineTextFormatChange(elements: HTMLElement[]): void {
    const affectedPages = this.getAffectedPagesForBlocks(elements);
    if (affectedPages.length === 0) return;

    this.updateToolbarSelectionState();
    const overflow = affectedPages.find((page) => this.layoutService.pageOverflows(page));
    if (overflow && affectedPages.length <= 2 && !elements.some((element) => element.closest("[data-hwe-title-group]"))) {
      this.scheduleRebalance(overflow, false, {
        compactPages: false,
        includePreviousPage: false,
        overflowOnly: true,
      });
      return;
    }
    this.scheduleRebalance(affectedPages[0], true, {
      compactPages: true,
      force: true,
      includePreviousPage: false,
      affectedThroughPage: affectedPages[affectedPages.length - 1],
    });
  }

  private markEditedAfterStyleChange(blocks: HTMLElement[], regroupTitles = false): void {
    const affectedPages = this.getAffectedPagesForBlocks(blocks);
    if (affectedPages.length === 0) return;

    this.updateToolbarSelectionState();

    if (regroupTitles) {
      this.scheduleRebalance(affectedPages[0], true, {
        force: true,
        includePreviousPage: true,
        affectedThroughPage: affectedPages[affectedPages.length - 1],
      });
      return;
    }

    const firstOverflowPage = affectedPages.find((page) => this.layoutService.pageOverflows(page));
    if (firstOverflowPage) {
      this.scheduleRebalance(firstOverflowPage, false, {
        includePreviousPage: false,
        compactPages: false,
        overflowOnly: affectedPages.length <= 2,
        affectedThroughPage: affectedPages[affectedPages.length - 1],
      });
    }
  }

  private getAffectedPagesForBlocks(blocks: HTMLElement[]): HTMLElement[] {
    const affectedPageSet = new Set(
      blocks
        .map((block) => block.closest<HTMLElement>(".hwe-page"))
        .filter((page): page is HTMLElement => Boolean(page))
    );

    return this.pages.filter((page) => affectedPageSet.has(page));
  }

  private onPageKeyDown(event: KeyboardEvent): void {
    if (this.historyController.handleShortcut(event)) return;
    if (event.key === "Backspace" || event.key === "Delete") this.historyController.rememberViewState();

    if (
      (event.key === "Backspace" || event.key === "Delete") &&
      !event.defaultPrevented && !event.isComposing &&
      !event.altKey && !event.ctrlKey && !event.metaKey && !event.shiftKey &&
      this.imageResizeController.selectImageForDeletion()
    ) {
      return;
    }

    // if (this.listCommandController.handleKeyDown(event)) return;

    if (event.ctrlKey && event.key.toLowerCase() === "s") {
      event.preventDefault();
      void this.save();
    }

    if (event.key === "Backspace" || event.key === "Delete") {
      const snapshot = this.documentSelection.readSelection();
      if (snapshot?.collapsed) {
        const affected = this.pageBackspaceController.handleBoundaryDelete(
          event.key === "Backspace" ? "backward" : "forward",
          snapshot.range,
          { pages: this.pages, onContentChanged: () => undefined }
        );
        if (affected) {
          event.preventDefault();
          this.markEditedAndRebalance(affected, true);
          return;
        }
      }
    }

    if (
      event.key === "Backspace" &&
      this.pageBackspaceController.handleBackspaceAtPageStart(event, {
        pages: this.pages,
        onContentChanged: (previousPage) => {
          this.updateToolbarSelectionState();
          this.scheduleRebalance(previousPage, true, { includePreviousPage: true });
          this.historyController.recordNow();
          this.updateDirtyState(this.collectHtml());
        },
      })
    ) {
      return;
    }

    if (event.key === "Backspace" || event.key === "Delete") {
      const page = this.getPageAtSelection();
      if (page) this.pagesNeedingPull.add(page);
    }
  }

  private markEditedAndRebalance(element: HTMLElement, forceRebalance = false): void {
    const page = element.closest<HTMLElement>(".hwe-page");
    if (!page) return;
    this.updateToolbarSelectionState();
    this.scheduleRebalance(page, true, { includePreviousPage: false, force: forceRebalance });
    this.historyController.recordNow();
    this.updateDirtyState(this.collectHtml());
  }

  private markImageEdited(image: HTMLImageElement): void {
    const page = image.closest<HTMLElement>(".hwe-page");
    if (!page) return;

    this.updateToolbarSelectionState();
    this.layoutService.applyOfficialTableWidths(page);
    this.scheduleRebalance(page, false, {
      compactPages: false,
      includePreviousPage: false,
    });
    this.historyController.recordNow();
    this.updateDirtyState(this.collectHtml());
  }

  private markTableColumnsChanged(table: HTMLTableElement): void {
    const page = this.getFirstTableFlowPage(table) ?? table.closest<HTMLElement>(".hwe-page");
    if (!page) return;

    this.updateToolbarSelectionState();
    this.layoutService.applyOfficialTableWidths(page);
    this.scheduleRebalance(page, true, {
      compactPages: true,
      includePreviousPage: true,
      force: true,
    });
    this.historyController.recordNow();
    this.updateDirtyState(this.collectHtml());
  }

  private markTableTextFormattingChanged(table: HTMLTableElement): void {
    const page = this.getFirstTableFlowPage(table) ?? table.closest<HTMLElement>(".hwe-page");
    if (!page) return;

    this.scheduleRebalance(page, true, {
      compactPages: true,
      includePreviousPage: false,
      force: true,
    });
    this.historyController.recordNow();
    this.updateDirtyState(this.collectHtml());
  }

  private getFirstTableFlowPage(table: HTMLTableElement): HTMLElement | null {
    const flowId = table.getAttribute("data-hwe-table-flow-id");
    if (!flowId) return table.closest<HTMLElement>(".hwe-page");

    return (
      this.pages.find((page) =>
        Array.from(page.querySelectorAll<HTMLTableElement>(".hwe-page-inner table")).some(
          (candidate) => candidate.getAttribute("data-hwe-table-flow-id") === flowId
        )
      ) ?? null
    );
  }

  private isDeleteInput(inputType: string): boolean {
    return inputType.startsWith("delete") || inputType === "historyUndo";
  }

  private isEnterInput(inputType: string): boolean {
    return inputType === "insertParagraph" || inputType === "insertLineBreak";
  }

  private async save(): Promise<void> {

    if(this.isSaving) return;

    const saveButton = this.toolbar.getSaveButton();
    saveButton.disabled = true;
    this.isSaving = true;
    this.setStatus("Guardando...", "saving");

    try {
      await this.refreshDynamicHeaderBeforeSave();

      const html = this.collectHtml();
      const printHtml = this.collectPrintHtml();
      await saveHtmlToFileField(
        this.baseUrl,
        this.entityName,
        this.entityId,
        this.fieldName,
        html,
        this.currentFileName
      );
      await this.savePrintHtml(printHtml);

      this.lastSavedHtml = this.documentSerializer.normalizeHtmlForDirtyCheck(html);
      this.updateDirtyState(this.collectHtml());

      this.setStatus("Guardado correctamente", "success");
      window.setTimeout(() => this.setStatus("", ""), 3000);
    } catch (err) {
      this.setStatus(`Error al guardar: ${(err as Error).message}`, "error");
    } finally {
      saveButton.disabled = false;
      this.isSaving = false;
    }
  }

  private async refreshDynamicHeaderBeforeSave(): Promise<void> {
    if (!this.shouldLoadDynamicHeader()) return;

    const nextHeaderHtml = await this.fetchWrappedDynamicHeaderHtml();
    const alreadyCurrent =
      this.dynamicHeaderLoaded &&
      this.dynamicHeaderHtml === nextHeaderHtml &&
      this.pages.some((page) => page.querySelector(API_HEADER_SELECTOR));
    if (alreadyCurrent) return;

    const currentHtml = this.collectHtml();
    this.dynamicHeaderHtml = nextHeaderHtml;
    this.dynamicHeaderLoaded = true;
    await this.renderAndPaginate(currentHtml || "<p><br></p>");
  }

  private async ensureInitialPrintHtmlSaved(): Promise<void> {
    if (!this.printHtmlFieldName) return;

    const isPreparedFileEmpty = await isFileFieldEmpty(
      this.baseUrl,
      this.entityName,
      this.entityId,
      this.printHtmlFieldName
    );
    if (!isPreparedFileEmpty) return;

    await this.refreshDynamicHeaderBeforeSave();
    await this.savePrintHtml(this.collectPrintHtml());
  }

  private async savePrintHtml(printHtml: string): Promise<void> {
    if (!this.printHtmlFieldName) return;

    await saveHtmlToFileField(
      this.baseUrl,
      this.entityName,
      this.entityId,
      this.printHtmlFieldName,
      printHtml,
      this.getPrintHtmlFileName()
    );
  }

  private getPrintHtmlFileName(): string {
    const baseName = this.currentFileName.replace(/\.(?:html?|xhtml)$/i, "") || "content";
    return `${baseName}.print.html`;
  }

  async exportPdf(): Promise<void> {
    const html = this.collectPrintHtml();
    const frame = document.createElement("iframe");
    frame.title = "Exportar PDF";
    frame.style.cssText = "position:fixed;right:0;bottom:0;width:0;height:0;border:0;";
    frame.setAttribute("aria-hidden", "true");
    this.root.appendChild(frame);

    const doc = frame.contentDocument;
    if (!doc) {
      frame.remove();
      this.setStatus("No se pudo preparar la exportacion a PDF.", "error");
      return;
    }

    doc.open();
    doc.write(html);
    doc.close();

    window.setTimeout(() => {
      frame.contentWindow?.focus();
      frame.contentWindow?.print();
      window.setTimeout(() => frame.remove(), 1000);
    }, 250);
    this.setStatus("Selecciona Guardar como PDF en el dialogo de impresion.", "success");
  }

  private collectHistoryHtml(): string {
    return this.documentSerializer.collectHistoryHtml(
      this.root,
      this.pages,
      this.pageSetup
    );
  }

  private collectHtml(): string {
    return this.documentSerializer.collectHtml(
      this.root,
      this.pages,
      this.pageSetup,
      this.paragraphStyleManager.cssText
    );
  }

  private collectPrintHtml(): string {
    return this.printHtmlExportService.createPrintHtml({
      root: this.root,
      pages: this.pages,
      pageSetup: this.pageSetup,
      additionalCss: this.paragraphStyleManager.cssText,
    });
  }

  private updatePageCount(): void {
    this.pageCountEl.textContent = `Paginas: ${this.pages.length}`;
    this.toolbar.setPageCount(this.pages.length);
  }

  private goToPage(pageNumber: number): void {
    if (this.root.inert || !Number.isInteger(pageNumber)) return;
    const page = this.pages[pageNumber - 1];
    if (!page) return;

    // Desplazar solo el documento; las coordenadas ya incluyen el zoom del editor.
    const pageRect = page.getBoundingClientRect();
    const workspaceRect = this.workspace.getBoundingClientRect();
    this.workspace.scrollTop += pageRect.top - workspaceRect.top - this.workspace.clientTop - 12;
  }

  private setStatus(message: string, type: StatusType): void {
    this.statusMsg.textContent = message;
    this.statusMsg.className = "hwe-status-msg" + (type ? ` ${type}` : "");
  }

  private updateToolbarSelectionState(): void {
    this.toolbar.setSelectionFormatting(this.selectionFormattingResolver.resolve());
  }

  private applyTextFormattingCommand(command: string, value?: string): boolean {
    const selection = this.documentSelection.readSelection();
    const paragraphCommand = ["justifyleft", "justifycenter", "justifyright", "justifyfull"]
      .includes(command.toLowerCase());
    if (selection?.collapsed && !paragraphCommand && this.documentSelection.isSafeSinglePageRange(selection.range)) return false;
    this.historyController.rememberViewState();
    const viewState = captureHistoryView(this.workspace);
    const affected = this.textSelectionFormatter.applyCommand(command, value);
    if (affected.length === 0) return true;
    restoreHistoryView(this.workspace, viewState);
    this.styleSelectionTracker.rememberTextSelection();
    this.markEditedAfterInlineTextFormatChange(affected);
    this.historyController.recordNow();
    this.updateDirtyState(this.collectHtml());
    return true;
  }

  private getPageInnerForNode(node: Node | null): HTMLElement | null {
    return this.documentSelection.getEditableInnerForNode(node);
  }

  private getPagesInSelection(): HTMLElement[] {
    const selection = this.documentSelection.readSelection();
    return selection?.pages ?? [];
  }

  private captureSymbolInsertionView(): SymbolInsertionView | null {
    const selection = this.documentSelection.readSelection();
    if (!selection?.pages.length) return null;
    const history = captureHistoryView(this.workspace);
    if (!history.anchor || !history.focus) return null;
    return { selection, history, paginationVersion: this.paginationVersion };
  }

  private restoreSymbolInsertionView(view: SymbolInsertionView): boolean {
    const { backward, range } = view.selection;
    if (view.paginationVersion !== this.paginationVersion || !this.workspace.contains(range.commonAncestorContainer)) {
      return restoreHistoryView(this.workspace, view.history, false);
    }

    // Conservar el extremo exacto de un formato en línea mientras exista el mismo DOM.
    this.workspace.focus({ preventScroll: true });
    const selection = window.getSelection();
    if (!selection) return false;
    if (backward) selection.setBaseAndExtent(range.endContainer, range.endOffset, range.startContainer, range.startOffset);
    else {
      selection.removeAllRanges();
      selection.addRange(range);
    }
    return true;
  }

  private prepareSymbolInsertion(): ((character: string) => boolean) | null {
    const view = this.captureSymbolInsertionView() ?? this.symbolToolbarView;
    if (!view) {
      this.setStatus(SYMBOL_INSERTION_POSITION_MESSAGE, "error");
      return null;
    }

    if (this.statusMsg.textContent === SYMBOL_INSERTION_POSITION_MESSAGE) this.setStatus("", "");
    return (character) => {
      if (this.root.inert) return false;
      const restored = this.restoreSymbolInsertionView(view);
      const target = restored ? this.documentSelection.readSelection() : null;
      if (!target?.pages.length) {
        this.setStatus(SYMBOL_INSERTION_POSITION_MESSAGE, "error");
        return false;
      }

      this.historyController.flushPendingRecord();
      if (!this.replaceSelectedText(target.range, character)) return false;
      this.historyController.recordNow();
      return true;
    };
  }

  private replaceSelectedText(
    range: Range,
    replacement: string,
    inputType?: string
  ): boolean {
    this.historyController.rememberViewState();
    const page = this.documentSelection.replaceSelection(range, replacement);
    if (!page) return false;
    const inner = page.querySelector<HTMLElement>(".hwe-page-inner");
    if (!inner) return false;
    if (inputType === "insertParagraph") this.splitParagraphAtSelection();
    else if (inputType === "insertLineBreak") this.insertLineBreakAtSelection();

    this.blankLineController.syncEditableBlankBlocks(inner, false);
    if (this.tableDomIntegrityController.normalize(inner)) this.layoutService.applyOfficialTableWidths(page);
    this.updateToolbarSelectionState();
    this.scheduleRebalance(page, true, {
      compactPages: true,
      includePreviousPage: true,
    });
    this.historyController.scheduleRecord();
    this.updateDirtyState(this.collectHtml());
    return true;
  }

  private splitParagraphAtSelection(preserveFlow = false): void {
    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0 || !selection.isCollapsed) return;
    const range = selection.getRangeAt(0).cloneRange();
    const element = range.startContainer.nodeType === Node.ELEMENT_NODE
      ? range.startContainer as HTMLElement
      : range.startContainer.parentElement;
    const block = element?.closest<HTMLElement>("p, h1, h2, h3, h4, h5, h6, blockquote, pre");
    if (!block || !block.closest(".hwe-page-inner") || block.closest("td, th")) {
      this.insertLineBreakAtSelection();
      return;
    }
    const afterRange = range.cloneRange();
    afterRange.setEnd(block, block.childNodes.length);
    const after = afterRange.extractContents();
    const next = block.cloneNode(false) as HTMLElement;
    if (!preserveFlow) {
      next.removeAttribute("data-hwe-text-flow-id");
      next.removeAttribute("data-hwe-text-fragment");
    }
    next.appendChild(after);
    if (!next.hasChildNodes()) next.appendChild(document.createElement("br"));
    block.parentNode?.insertBefore(next, block.nextSibling);
    const caret = document.createRange();
    caret.setStart(next, 0);
    caret.collapse(true);
    selection.removeAllRanges();
    selection.addRange(caret);
  }

  private insertLineBreakAtSelection(): void {
    const selection = window.getSelection();
    if (!selection || selection.rangeCount === 0 || !selection.isCollapsed) return;
    const range = selection.getRangeAt(0);
    const br = document.createElement("br");
    range.insertNode(br);
    range.setStartAfter(br);
    range.collapse(true);
    selection.removeAllRanges();
    selection.addRange(range);
  }

  private getPageAtSelection(): HTMLElement | null {
    const selection = window.getSelection();
    for (const node of [selection?.focusNode, selection?.anchorNode]) {
      const inner = this.getPageInnerForNode(node ?? null);
      const page = inner?.closest<HTMLElement>(".hwe-page");
      if (page && this.pages.includes(page)) return page;
    }
    return null;
  }

  private getPageAtPoint(x: number, y: number): HTMLElement | null {
    const range = this.getRangeAtPoint(x, y);
    const node = range?.startContainer ?? null;
    const inner = this.getPageInnerForNode(node);
    const page = inner?.closest<HTMLElement>(".hwe-page");
    return page && this.pages.includes(page) ? page : null;
  }

  private getRangeAtPoint(x: number, y: number): Range | null {
    const doc = this.workspace.ownerDocument;
    const point = doc.caretPositionFromPoint?.(x, y);
    const source = point
      ? { node: point.offsetNode, offset: point.offset }
      : (() => {
          const range = doc.caretRangeFromPoint?.(x, y);
          return range ? { node: range.startContainer, offset: range.startOffset } : null;
        })();
    if (!source || !this.workspace.contains(source.node)) return null;
    const range = doc.createRange();
    range.setStart(source.node, source.offset);
    range.collapse(true);
    return range;
  }

  private shouldBlockUnsafeCrossPageEdit(inputType: string): boolean {
    if (!this.isDeleteInput(inputType) && !inputType.startsWith("insert")) return false;
    const snapshot = this.documentSelection.readSelection();
    if (!snapshot) return false;
    const { range } = snapshot;
    if (!snapshot.collapsed) return !this.documentSelection.isSafeSinglePageRange(range);
    const backward = inputType === "deleteContentBackward" || inputType === "deleteWordBackward" ||
      inputType === "deleteSoftLineBackward" || inputType === "deleteHardLineBackward";
    const forward = inputType === "deleteContentForward" || inputType === "deleteWordForward" ||
      inputType === "deleteSoftLineForward" || inputType === "deleteHardLineForward";
    if (!backward && !forward) return false;
    return this.documentSelection.isAtPageBoundary(range, backward ? "backward" : "forward");
  }

  private getActiveEditable(): HTMLElement | null {
    const active = document.activeElement as HTMLElement | null;
    const selection = window.getSelection();
    const anchorNode = selection?.anchorNode;
    const anchorInner = this.getPageInnerForNode(anchorNode ?? null);
    if (anchorInner) return anchorInner;
    const focusInner = this.getPageInnerForNode(selection?.focusNode ?? null);
    if (focusInner) return focusInner;

    if (active === this.workspace && this.pages.length > 0) return this.getEditableForPageIndex(0);
    return null;
  }

  private getEditableForPageIndex(pageIndex: number): HTMLElement | null {
    if (this.pages.length === 0) return null;

    const safeIndex = Math.max(0, Math.min(pageIndex, this.pages.length - 1));
    return this.pages[safeIndex].querySelector<HTMLElement>(".hwe-page-inner");
  }

  private shouldRebalancePage(
    page: HTMLElement,
    startPageIndex: number,
    pullFromNextPages: boolean
  ): boolean {
    if (this.layoutService.pageOverflows(page)) return true;
    return pullFromNextPages && startPageIndex >= 0 && startPageIndex < this.pages.length - 1;
  }

  private shouldPreserveWorkspaceScroll(): boolean {
    const active = document.activeElement;
    return !!active && this.root.contains(active);
  }

  private restoreWorkspaceScroll(scrollTop: number, scrollLeft: number): void {
    this.workspace.scrollTop = scrollTop;
    this.workspace.scrollLeft = scrollLeft;
  }

  private restoreCaretViewport(marker: HTMLElement | null, previousTop: number | null): void {
    if (!marker || !marker.parentNode || previousTop === null) return;

    const currentTop = marker.getBoundingClientRect().top;
    this.workspace.scrollTop += currentTop - previousTop;
  }

  async loadHtml(html: string): Promise<void> {
    await this.withDocumentLoading(async () => {
      this.styleSelectionTracker.clear();
      await this.renderAndPaginate(html || "<p><br></p>");
      this.historyController.reset();
      this.setStatus("", "");
    });
  }

  resize(width?: number, height?: number): void {
    this.allocatedWidth = width;
    this.allocatedHeight = height;
    this.applyAllocatedSize();
    this.renderDeferredWhenVisible();
  }

  getHtml(): string {
    return this.collectHtml();
  }

  destroy(): void {
    this.styleSelectionTracker.clear();
    this.imageHydrationRun++;
    this.diagnosticsController?.destroy();
    if (this.rebalanceFrame !== undefined) {
      window.cancelAnimationFrame(this.rebalanceFrame);
    }
    if (this.selectionFrame !== undefined) {
      window.cancelAnimationFrame(this.selectionFrame);
    }
    if (this.deferredRenderFrame !== undefined) {
      window.cancelAnimationFrame(this.deferredRenderFrame);
    }
    this.historyController.destroy();
    this.resizeObserver?.disconnect();
    document.removeEventListener("selectionchange", this.handleSelectionChange);
    document.removeEventListener("pointerup", this.handleWorkspacePointerUp);
    document.removeEventListener("pointercancel", this.handleWorkspacePointerUp);
    this.imageResizeController?.destroy();
    this.tableColumnResizeController?.destroy();
    this.tableCommandController?.destroy();
    this.tableSelectionController?.destroy();
    this.paragraphStyleManager?.destroy();
    this.symbolPicker?.close();
    this.toolbar?.destroy();
    this.documentSearch?.destroy();
    this.paginator?.destroy();
    this.revokeRuntimeHeaderLogoSrc();
    this.container.innerHTML = "";
  }

  private applyAllocatedSize(): void {
    const width = this.formatHostWidth(this.allocatedWidth);
    const height = this.formatHostHeight(this.allocatedHeight);

    this.container.style.width = width;
    this.container.style.height = height;
    this.container.style.minHeight = this.formatHostMinHeight(this.allocatedHeight);
    this.container.style.overflow = "hidden";
    this.container.style.display = "flex";
    this.container.style.flexDirection = "column";
  }

  private renderDeferredWhenVisible(): void {
    if (!this.deferredRenderHtml || this.deferredRenderFrame !== undefined) return;

    this.deferredRenderFrame = window.requestAnimationFrame(() => {
      this.deferredRenderFrame = undefined;
      if (!this.deferredRenderHtml || !this.canMeasureLayout()) return;

      const html = this.deferredRenderHtml;
      this.deferredRenderHtml = null;
      hweDebugLog("editor.renderDeferredWhenVisible", {
        htmlLength: html.length,
      });
      void this.withDocumentLoading(() => this.renderAndPaginate(html)).catch((error) => {
        console.error("[HtmlWordEditor] deferred render error:", error);
      });
    });
  }

  private canMeasureLayout(): boolean {
    if (!this.root?.isConnected || !this.workspace?.isConnected) return false;

    const rootRect = this.root.getBoundingClientRect();
    const workspaceRect = this.workspace.getBoundingClientRect();
    return rootRect.width > 20 && rootRect.height > 20 && workspaceRect.height > 20;
  }

  private formatHostWidth(value: number | undefined): string {
    if (this.isPcfHost) return "100%";

    return typeof value === "number" && Number.isFinite(value) && value > 0
      ? `${value}px`
      : "100%";
  }

  private formatHostHeight(value: number | undefined): string {
    if (this.isPcfHost) {
      return this.hasAllocatedSize(value) ? "100%" : `${DEFAULT_MODEL_DRIVEN_EDITOR_HEIGHT_PX}px`;
    }

    if (this.hasAllocatedSize(value)) {
      return `${value}px`;
    }

    return "100%";
  }

  private formatHostMinHeight(value: number | undefined): string {
    if (this.isPcfHost) {
      return this.hasAllocatedSize(value) ? "0" : `${DEFAULT_MODEL_DRIVEN_EDITOR_HEIGHT_PX}px`;
    }

    return "0";
  }

  private hasAllocatedSize(value: number | undefined): value is number {
    return typeof value === "number" && Number.isFinite(value) && value > 0;
  }

  private updateDirtyState(currentHtml: string): void {
    if (this.lastSavedHtml === null) return; 
    
    const normalizeHtml = this.documentSerializer.normalizeHtmlForDirtyCheck(currentHtml);

    const dirty = normalizeHtml !== this.lastSavedHtml;
    this.options.onDirtyChanged?.(dirty);
  }

}


interface IInputs {
  htmlContent: ComponentFramework.PropertyTypes.StringProperty;
  entityName: ComponentFramework.PropertyTypes.StringProperty;
  fieldName: ComponentFramework.PropertyTypes.StringProperty;
  printHtmlFieldName: ComponentFramework.PropertyTypes.StringProperty;
  styleEntitySetName: ComponentFramework.PropertyTypes.StringProperty;
  styleClassField: ComponentFramework.PropertyTypes.StringProperty;
  styleCssField: ComponentFramework.PropertyTypes.StringProperty;
  styleStateField: ComponentFramework.PropertyTypes.StringProperty;
  styleDropdownField: ComponentFramework.PropertyTypes.StringProperty;
  styleDocumentTypeField: ComponentFramework.PropertyTypes.StringProperty;
  styleDocumentTypeDropdownValue: ComponentFramework.PropertyTypes.StringProperty;
  styleTypeField: ComponentFramework.PropertyTypes.StringProperty;
  styleTypeStyleValue: ComponentFramework.PropertyTypes.StringProperty;
  styleTypeFontValue: ComponentFramework.PropertyTypes.StringProperty;
  runtimeHeaderLogoEntitySetName: ComponentFramework.PropertyTypes.StringProperty;
  runtimeHeaderLogoImageField: ComponentFramework.PropertyTypes.StringProperty;
  runtimeHeaderLogoIdField: ComponentFramework.PropertyTypes.StringProperty;
  runtimeHeaderLogoNameField: ComponentFramework.PropertyTypes.StringProperty;
  runtimeHeaderLogoNameValue: ComponentFramework.PropertyTypes.StringProperty;
}
