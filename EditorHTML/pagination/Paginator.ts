import { KeepTogetherController } from "./KeepTogetherController";
import { TablePaginator } from "./TablePaginator";
import { TextBlockSplitter } from "./TextBlockSplitter";
import { getPageContentBounds } from "./PageContentGeometry";
import { hweDebugLog, hweDebugStart } from "../debug/DebugLogger";
import { FIGURE_IMAGE_SELECTOR } from "../dom/DocumentImages";
import {
  AUTO_IMAGE_MAX_HEIGHT,
  CONTAINER_FLOW_ID,
  ensureFlowIdentity,
  GENERATED_ROW_GROUP,
  ROW_GROUP_ORIGIN,
} from "./FlowIdentity";
import {
  getContentHeight,
  getContentLimitBottom,
  getInner,
  getMeaningfulChildren,
  isEditableBlankBlock,
  isEmptyNode,
  isManualPageBreak,
  isSplittableContainer as isFlowSplittableContainer,
  isSplittableTextBlock,
  isTableElement,
  isTableFlowWrapper,
  pageOverflows,
  shouldPreserveContainerShell,
} from "./PaginatorDom";

export type PageFactory = (html?: string) => HTMLElement;
export type OnPagesChanged = (pages: HTMLElement[]) => void;
export type OnPageCreated = (page: HTMLElement, afterPage: HTMLElement | null) => void;

export interface RebalanceOptions {
  /** Last page edited by a local operation; enables convergence at an unchanged boundary. */
  affectedThroughPage?: HTMLElement;
  includePreviousPage?: boolean;
  compactPages?: boolean;
  force?: boolean;
  overflowOnly?: boolean;
}

export class Paginator {
  private static readonly MAX_STABILIZE_MS = 700;
  private static readonly MAX_RESOLVE_MS = 450;
  private static readonly MAX_SPLIT_MS = 180;

  private pages: HTMLElement[] = [];
  private readonly pageFactory: PageFactory;
  private readonly onPagesChanged: OnPagesChanged;
  private readonly onPageCreated?: OnPageCreated;
  private readonly keepTogetherController = new KeepTogetherController();
  private readonly tablePaginator = new TablePaginator();
  private readonly textBlockSplitter = new TextBlockSplitter();
  private rebalancing = false;

  constructor(
    pageFactory: PageFactory,
    onPagesChanged: OnPagesChanged,
    onPageCreated?: OnPageCreated
  ) {
    this.pageFactory = pageFactory;
    this.onPagesChanged = onPagesChanged;
    this.onPageCreated = onPageCreated;
  }

  setPages(pages: HTMLElement[]): void {
    this.pages = [...pages];
    this.onPagesChanged(this.pages);
  }

  setKeepWithNextStyles(classNames: readonly string[]): void {
    this.keepTogetherController.setKeepWithNextStyles(classNames);
  }

  needsTextRegroup(page: HTMLElement): boolean {
    const index = this.pages.indexOf(page);
    const inner = getInner(page);
    if (index < 0 || !inner) return false;

    const nodes = getMeaningfulChildren(inner).flatMap((node) => this.getTextRegroupCandidates(node));
    if (nodes.length === 0) return false;

    const previous = this.getEdgeFlowNode(this.pages[index - 1], true);
    const next = this.getEdgeFlowNode(this.pages[index + 1], false);
    if (previous) nodes.unshift(previous);
    if (next) nodes.push(next);
    return this.keepTogetherController.needsTextRegroup(inner, nodes);
  }

  getPages(): HTMLElement[] {
    return [...this.pages];
  }

  repaginateAll(): void {
    if (this.rebalancing) return;

    const done = hweDebugStart("paginator.repaginateAll", {
      pages: this.pages.length,
    });
    this.rebalancing = true;
    try {
      this.repaginateFromIndex(0);
      this.onPagesChanged(this.pages);
    } finally {
      this.rebalancing = false;
      done({
        pages: this.pages.length,
      });
    }
  }

  rebalanceFromPage(page: HTMLElement, options: RebalanceOptions = {}): void {
    if (this.rebalancing) return;

    const index = this.pages.indexOf(page);
    if (index === -1) return;

    const includePreviousPage = options.includePreviousPage ?? true;
    const done = hweDebugStart("paginator.rebalanceFromPage", {
      compactPages: options.compactPages ?? true,
      includePreviousPage,
      index,
      pages: this.pages.length,
    });

    this.rebalancing = true;
    try {
      const start = includePreviousPage ? Math.max(0, index - 1) : index;
      if (options.affectedThroughPage && this.pages.includes(options.affectedThroughPage)) {
        this.repaginateUntilStable(start, options);
      } else {
        this.repaginateFromIndex(start, options);
      }
      this.onPagesChanged(this.pages);
    } finally {
      this.rebalancing = false;
      done({
        pages: this.pages.length,
      });
    }
  }

  pushOverflowForwardFromPage(page: HTMLElement): boolean {
    if (this.rebalancing) return false;

    const index = this.pages.indexOf(page);
    if (index === -1) return false;

    const done = hweDebugStart("paginator.pushOverflowForwardFromPage", {
      index,
      pageOverflows: pageOverflows(page),
      pages: this.pages.length,
    });
    this.rebalancing = true;
    try {
      const moved = this.resolveOverflow(index);
      this.trimLeadingBlankBlocksFromContinuationPages();
      this.removeEmptyPages();
      this.onPagesChanged(this.pages);
      const pageStillOverflows = this.pages[index] ? pageOverflows(this.pages[index]) : false;
      done({
        moved,
        pageStillOverflows,
        pages: this.pages.length,
      });
      return moved && !pageStillOverflows;
    } finally {
      this.rebalancing = false;
    }
  }

  destroy(): void {
    this.pages = [];
  }

  private repaginateFromIndex(startIndex: number, options: RebalanceOptions = {}): void {
    const safeStart = Math.max(0, Math.min(startIndex, this.pages.length - 1));
    const shouldCompactPages = options.compactPages ?? true;
    const done = hweDebugStart("paginator.repaginateFromIndex", {
      compactPages: shouldCompactPages,
      pages: this.pages.length,
      startIndex: safeStart,
    });
    const merged = this.mergeFlowFragments(this.collectNodesFromIndex(safeStart));
    const nodes = this.keepTogetherController.groupFlowNodes(
      merged.flatMap((node) => this.splitTextFlowColumn(node))
    );

    this.trimPagesFromIndex(safeStart);

    let pageIndex = safeStart;
    for (const node of nodes) {
      pageIndex = this.appendNodeFlowing(node, pageIndex);
      // Terminar de repartir este bloque antes de insertar el contenido siguiente.
      this.resolveOverflow(pageIndex);
      pageIndex = this.pages.length - 1;
    }

    this.stabilizeOverflow();
    if (shouldCompactPages) this.compactPages();
    this.stabilizeOverflow();
    this.trimLeadingBlankBlocksFromContinuationPages();
    this.removeEmptyPages();
    done({
      nodes: nodes.length,
      pages: this.pages.length,
    });
  }

  private repaginateUntilStable(startIndex: number, options: RebalanceOptions): void {
    const original = [...this.pages];
    const affectedEnd = Math.max(startIndex, original.indexOf(options.affectedThroughPage!));
    let end = Math.min(original.length, affectedEnd + 3);
    let start = startIndex;
    // Keep unvisited pages intact. Include two following pages so a title or
    // split paragraph at the edit boundary can settle before testing convergence.
    this.pages = original.slice(0, end);
    while (true) {
      const boundary = getInner(original[end - 1])?.innerHTML;
      try {
        this.repaginateFromIndex(start, options);
      } catch (error) {
        this.pages.push(...original.slice(end));
        throw error;
      }
      const last = this.pages[this.pages.length - 1];
      const stable = boundary !== undefined && getInner(last)?.innerHTML === boundary && !pageOverflows(last);
      if (stable || end === original.length) {
        this.pages.push(...original.slice(end));
        return;
      }
      // Revisit the last two generated pages, then consume another small batch.
      // Earlier pages have already been compacted and no longer need rebuilding.
      start = Math.max(startIndex, this.pages.length - 2);
      const nextEnd = Math.min(original.length, end + 2);
      this.pages.push(...original.slice(end, nextEnd));
      end = nextEnd;
    }
  }

  private stabilizeOverflow(): void {
    let safety = 0;
    const startedAt = performance.now();

    while (safety++ < 200) {
      if (performance.now() - startedAt > Paginator.MAX_STABILIZE_MS) {
        hweDebugLog("paginator.stabilizeOverflow.timeBudgetExceeded", {
          elapsedMs: Math.round((performance.now() - startedAt) * 100) / 100,
          iterations: safety - 1,
          pages: this.pages.length,
        });
        break;
      }

      const overflowingIndex = this.pages.findIndex((page) => pageOverflows(page));
      if (overflowingIndex === -1) break;

      const moved = this.resolveOverflow(overflowingIndex);
      if (!moved) {
        hweDebugLog("paginator.stabilizeOverflow.unresolved", {
          overflowingIndex,
          pages: this.pages.length,
        });
        break;
      }
    }
  }

  private collectNodesFromIndex(startIndex: number): ChildNode[] {
    const nodes: ChildNode[] = [];

    this.pages.slice(startIndex).forEach((page) => {
      const inner = getInner(page);
      if (!inner) return;

      this.keepTogetherController.preserveTitleBlankBarriers(inner);
      getMeaningfulChildren(inner).forEach((node) => {
        nodes.push(...this.flattenFlowNode(node));
      });
    });

    return nodes;
  }

  private mergeFlowFragments(nodes: ChildNode[]): ChildNode[] {
    const merged: ChildNode[] = [];

    nodes.forEach((node) => {
      if (node.nodeType === Node.ELEMENT_NODE &&
          (node as HTMLElement).classList.contains("hwe-text-flow-column")) {
        this.mergeFlowFragments(Array.from(node.childNodes));
      }
      const previous = merged[merged.length - 1];
      if (this.shouldMergeTableFragments(previous, node)) {
        this.mergeTableRows(previous as HTMLElement, node as HTMLElement);
        return;
      }

      if (this.shouldMergeTextFragments(previous, node)) {
        this.mergeTextBlockContents(previous as HTMLElement, node as HTMLElement);
        return;
      }

      merged.push(node);
    });

    return merged;
  }

  private shouldMergeTableFragments(
    previous: ChildNode | undefined,
    current: ChildNode
  ): boolean {
    if (!previous || !isTableElement(previous) || !isTableElement(current)) {
      return false;
    }

    const previousId = (previous as HTMLElement).getAttribute("data-hwe-table-flow-id");
    const currentId = (current as HTMLElement).getAttribute("data-hwe-table-flow-id");
    return !!previousId && previousId === currentId;
  }

  private mergeTableRows(targetTable: HTMLElement, sourceTable: HTMLElement): void {
    const targetBody = this.getOrCreateTableBody(targetTable);
    this.getTableBodyRows(sourceTable).forEach((row) => targetBody.appendChild(row));
    // Rebalancing gathers rows into one tbody; retain their original grouping
    // for comparison, just as when TablePaginator creates an overflow tbody.
    if (Array.from(targetBody.children).every((row) => row.hasAttribute(ROW_GROUP_ORIGIN))) {
      targetBody.setAttribute(GENERATED_ROW_GROUP, "true");
    }
    sourceTable.remove();
  }

  private shouldMergeTextFragments(
    previous: ChildNode | undefined,
    current: ChildNode
  ): boolean {
    if (
      !previous ||
      previous.nodeType !== Node.ELEMENT_NODE ||
      current.nodeType !== Node.ELEMENT_NODE
    ) {
      return false;
    }

    const previousElement = previous as HTMLElement;
    const currentElement = current as HTMLElement;
    if (previousElement.tagName !== currentElement.tagName) return false;

    if (previousElement.getAttribute("class") !== currentElement.getAttribute("class") ||
        previousElement.getAttribute("style") !== currentElement.getAttribute("style")) return false;
    if (currentElement.classList.contains("hwe-text-flow-column") &&
        previousElement.lastElementChild && currentElement.firstElementChild &&
        this.shouldMergeTextFragments(previousElement.lastElementChild, currentElement.firstElementChild)) return true;
    const attribute = currentElement.classList.contains("hwe-text-flow-column")
      ? CONTAINER_FLOW_ID : "data-hwe-text-flow-id";
    const previousId = previousElement.getAttribute(attribute);
    const currentId = currentElement.getAttribute(attribute);
    return !!previousId && previousId === currentId;
  }

  private mergeTextBlockContents(targetBlock: HTMLElement, sourceBlock: HTMLElement): void {
    while (sourceBlock.firstChild) {
      targetBlock.appendChild(sourceBlock.firstChild);
    }

    targetBlock.removeAttribute("data-hwe-text-fragment");
    sourceBlock.remove();
    if (targetBlock.classList.contains("hwe-text-flow-column")) {
      this.mergeFlowFragments(Array.from(targetBlock.childNodes));
    }
  }

  private getOrCreateTableBody(table: HTMLElement): HTMLElement {
    const existingBody = table.querySelector("tbody");
    if (existingBody) return existingBody as HTMLElement;

    const body = document.createElement("tbody");
    table.appendChild(body);
    return body;
  }

  private getTableBodyRows(table: HTMLElement): HTMLElement[] {
    const thead = table.querySelector("thead");
    return (Array.from(table.querySelectorAll("tr")) as HTMLElement[]).filter(
      (row) => !thead?.contains(row)
    );
  }

  private getEdgeFlowNode(page: HTMLElement | undefined, last: boolean): ChildNode | undefined {
    const inner = getInner(page);
    if (!inner) return undefined;

    const children = getMeaningfulChildren(inner);
    const edge = children[last ? children.length - 1 : 0];
    if (!edge) return undefined;

    const nodes = this.getTextRegroupCandidates(edge);
    return nodes[last ? nodes.length - 1 : 0];
  }

  private getTextRegroupCandidates(node: ChildNode): ChildNode[] {
    return this.flattenFlowNode(node).flatMap((part) => {
      const blocks = this.getTextColumnBlocks(part);
      return blocks.length > 1 ? getMeaningfulChildren(part as HTMLElement) : [part];
    });
  }

  private getTextColumnBlocks(node: ChildNode): Element[] {
    if (node.nodeType !== Node.ELEMENT_NODE) return [];
    const element = node as HTMLElement;
    return element.matches(".hwe-text-flow-column[data-hwe-generated-wrapper='true']")
      ? Array.from(element.children).filter((child) => child.classList.contains("hwe-text-flow-block"))
      : [];
  }

  private splitTextFlowColumn(node: ChildNode): ChildNode[] {
    const blocks = this.getTextColumnBlocks(node);
    if (blocks.length < 2) return [node];

    // Enter may leave distinct paragraphs in one generated column after fragments are merged.
    const column = node as HTMLElement;
    const trailingColumns: HTMLElement[] = [];
    for (const block of blocks.slice(1).reverse()) {
      const part = column.cloneNode(false) as HTMLElement;
      part.removeAttribute(CONTAINER_FLOW_ID);
      for (let child: ChildNode | null = block; child;) {
        const next: ChildNode | null = child.nextSibling;
        part.appendChild(child);
        child = next;
      }
      trailingColumns.push(part);
    }
    return [column, ...trailingColumns.reverse()];
  }

  private flattenFlowNode(node: ChildNode): ChildNode[] {
    if (node.nodeType !== Node.ELEMENT_NODE) return [node];

    const element = node as HTMLElement;
    // Rebuild title associations after edits or style changes, and before merging continuations.
    if (this.keepTogetherController.isTitleGroup(element)) {
      return getMeaningfulChildren(element).flatMap((child) => this.flattenFlowNode(child));
    }
    if (!this.isSplittableContainer(element) || shouldPreserveContainerShell(element)) {
      return [node];
    }

    const children = getMeaningfulChildren(element);
    if (children.length === 0) return [];

    return children.flatMap((child) => this.flattenFlowNode(child));
  }

  private trimPagesFromIndex(startIndex: number): void {
    const keepBefore = this.pages.slice(0, startIndex);
    let page = this.pages[startIndex];

    if (!page) {
      page = this.pageFactory();
    }

    const inner = getInner(page);
    if (inner) inner.innerHTML = "";

    this.pages.slice(startIndex + 1).forEach((extraPage) => extraPage.remove());
    this.pages = [...keepBefore, page];
  }

  private appendNodeFlowing(node: ChildNode, pageIndex: number): number {
    let currentIndex = pageIndex;
    let currentPage = this.pages[currentIndex] ?? this.getOrCreateNextPage(currentIndex - 1);
    let currentInner = getInner(currentPage);
    if (!currentInner) return currentIndex;

    if (isManualPageBreak(node)) {
      currentInner.appendChild(node);
      this.getOrCreateNextPage(currentIndex);
      return currentIndex + 1;
    }

    this.prepareNodeForPage(node, currentPage);

    const pageHadContent = !!this.getFirstMeaningfulChild(currentInner);
    currentInner.appendChild(node);

    if (!pageOverflows(currentPage)) {
      return currentIndex;
    }

    if (
      !pageHadContent &&
      node.nodeType === Node.ELEMENT_NODE &&
      this.fitImagesToAvailableSpace(currentPage)
    ) {
      if (!pageOverflows(currentPage)) return currentIndex;
    }

    if (pageHadContent) {
      if (node.nodeType === Node.ELEMENT_NODE &&
          (node as HTMLElement).classList.contains("hwe-text-flow-column")) {
        const nextInner = getInner(this.getOrCreateNextPage(currentIndex));
        if (nextInner && this.splitContainerPreservingShell(node as HTMLElement, nextInner, currentPage)) {
          return currentIndex + 1;
        }
      }
      if (isTableElement(node)) {
        const nextPage = this.getOrCreateNextPage(currentIndex);
        const nextInner = getInner(nextPage);
        if (
          nextInner &&
          this.tablePaginator.splitTable(node as HTMLElement, nextInner, currentPage, {
            getContentLimitBottom: (inner) => getContentLimitBottom(inner),
            getInner: (page) => getInner(page),
          })
        ) {
          return currentIndex + 1;
        }
      }

      const keepWithPrevious = this.detachPreviousKeepWithNext(currentInner, node);
      currentInner.removeChild(node);
      const nextPage = this.getOrCreateNextPage(currentIndex);
      const nextInner = getInner(nextPage);
      if (!nextInner) return currentIndex;

      this.prepareNodeForPage(node, nextPage);

      if (keepWithPrevious) this.prepareNodeForPage(keepWithPrevious, nextPage);
      if (keepWithPrevious) nextInner.appendChild(keepWithPrevious);
      nextInner.appendChild(node);
      if (pageOverflows(nextPage)) {
        this.resolveOverflow(currentIndex + 1);
      }
      return currentIndex + 1;
    }

    this.resolveOverflow(currentIndex);

    if (pageOverflows(currentPage)) {
      return currentIndex;
    }

    const nextPage = this.pages[currentIndex + 1];
    if (!nextPage) return currentIndex;

    return currentIndex + 1;
  }

  private prepareNodeForPage(node: ChildNode | null, page: HTMLElement): void {
    if (!node || node.nodeType !== Node.ELEMENT_NODE) return;

    const element = node as HTMLElement;
    this.constrainAtomicElement(element, page);
    element
      .querySelectorAll<HTMLElement>(FIGURE_IMAGE_SELECTOR)
      .forEach((image) => this.constrainAtomicElement(image, page));
  }

  private constrainAtomicElement(element: HTMLElement, page: HTMLElement): void {
    if (element.matches(FIGURE_IMAGE_SELECTOR)) {
      const contentHeight = getContentHeight(page);
      element.style.maxWidth = "100%";
      element.style.maxHeight = `${contentHeight}px`;
      element.setAttribute(AUTO_IMAGE_MAX_HEIGHT, element.style.maxHeight);
      element.style.height = "auto";
      element.style.objectFit = "contain";
    }
  }

  private elementFitsOnFreshPage(element: HTMLElement, page: HTMLElement): boolean {
    const inner = getInner(page);
    if (!inner) return false;

    const bounds = getPageContentBounds(inner);
    const availableHeight = bounds.bottom - bounds.top;

    return element.getBoundingClientRect().height <= availableHeight + bounds.scale;
  }

  private resolveOverflow(index: number): boolean {
    let currentIndex = index;
    let safety = 0;
    let movedAny = false;
    const startedAt = performance.now();
    const done = hweDebugStart("paginator.resolveOverflow", {
      index,
      pages: this.pages.length,
    });

    while (currentIndex < this.pages.length && safety++ < 500) {
      if (performance.now() - startedAt > Paginator.MAX_RESOLVE_MS) {
        hweDebugLog("paginator.resolveOverflow.timeBudgetExceeded", {
          currentIndex,
          elapsedMs: Math.round((performance.now() - startedAt) * 100) / 100,
          iterations: safety - 1,
          pages: this.pages.length,
        });
        break;
      }

      const page = this.pages[currentIndex];
      const inner = getInner(page);

      if (!inner || !pageOverflows(page)) {
        currentIndex++;
        continue;
      }

      const nextPage = this.getOrCreateNextPage(currentIndex);
      const nextInner = getInner(nextPage);
      if (!nextInner) break;

      const moved = this.moveOverflowPiece(inner, nextInner, page, nextPage);
      movedAny = movedAny || moved;
      if (moved) {
        // The next page may already contain a continuation of this table.
        // Merge before measuring it, otherwise duplicate headers temporarily
        // displace more rows and trigger another overflow pass through the document.
        let previous: ChildNode | undefined;
        Array.from(nextInner.childNodes).forEach((node) => {
          if (this.shouldMergeTableFragments(previous, node)) {
            this.mergeTableRows(previous as HTMLElement, node as HTMLElement);
          } else {
            previous = node;
          }
        });
      }
      if (!moved) {
        hweDebugLog("paginator.resolveOverflow.noMove", {
          childCount: getMeaningfulChildren(inner).length,
          currentIndex,
          lastChild: this.describeNode(this.getLastMeaningfulChild(inner)),
          pageOverflows: pageOverflows(page),
        });
        currentIndex++;
      }
    }

    done({
      iterations: safety - 1,
      movedAny,
      pages: this.pages.length,
    });
    return movedAny;
  }

  private moveOverflowPiece(
    sourceInner: HTMLElement,
    targetInner: HTMLElement,
    page: HTMLElement,
    targetPage: HTMLElement
  ): boolean {
    if (this.moveMeasuredTextOverflow(sourceInner, targetInner, page)) return true;
    const lastChild = this.getLastMeaningfulChild(sourceInner);
    if (!lastChild) return false;

    if (
      lastChild.nodeType === Node.ELEMENT_NODE &&
      this.splitOrUnwrapSplittableContainer(
        lastChild as HTMLElement,
        targetInner,
        page
      )
    ) {
      return true;
    }

    if (
      lastChild.nodeType === Node.ELEMENT_NODE &&
      (lastChild as HTMLElement).tagName === "TABLE"
    ) {
      if (
        this.tablePaginator.splitTable(lastChild as HTMLElement, targetInner, page, {
          getContentLimitBottom: (inner) => getContentLimitBottom(inner),
          getInner: (currentPage) => getInner(currentPage),
        })
      ) {
        return true;
      }

      if (getMeaningfulChildren(sourceInner).length > 1) {
        const keepWithPrevious = this.detachPreviousKeepWithNext(sourceInner, lastChild);
        const targetReference = targetInner.firstChild;
        this.prepareNodeForPage(keepWithPrevious, targetPage);
        this.prepareNodeForPage(lastChild, targetPage);
        if (keepWithPrevious) targetInner.insertBefore(keepWithPrevious, targetReference);
        targetInner.insertBefore(lastChild, targetReference);
        return true;
      }

      return false;
    }

    if (
      lastChild.nodeType === Node.ELEMENT_NODE &&
      this.keepTogetherController.isKeepTogetherGroup(lastChild as HTMLElement)
    ) {
      if (this.fitImagesToAvailableSpace(page) && !pageOverflows(page)) {
        return true;
      }

      if (getMeaningfulChildren(sourceInner).length > 1) {
        this.prepareNodeForPage(lastChild, targetPage);
        targetInner.insertBefore(lastChild, targetInner.firstChild);
        return true;
      }

      if (this.keepTogetherController.isTitleGroup(lastChild as HTMLElement) &&
          this.splitOversizedTitleGroup(lastChild as HTMLElement, targetInner, page)) {
        return true;
      }
      this.keepTogetherController.unwrapGeneratedGroup(lastChild as HTMLElement);
      return true;
    }

    if (
      lastChild.nodeType === Node.ELEMENT_NODE &&
      this.shouldMoveTextBlockWhole(lastChild as HTMLElement, sourceInner, page)
    ) {
      const keepWithPrevious = this.detachPreviousKeepWithNext(sourceInner, lastChild);
      const targetReference = targetInner.firstChild;
      this.prepareNodeForPage(keepWithPrevious, targetPage);
      this.prepareNodeForPage(lastChild, targetPage);
      if (keepWithPrevious) targetInner.insertBefore(keepWithPrevious, targetReference);
      targetInner.insertBefore(lastChild, targetReference);
      hweDebugLog("paginator.moveOverflowPiece.textBlockWhole", {
        childCount: getMeaningfulChildren(sourceInner).length,
        tagName: (lastChild as HTMLElement).tagName,
      });
      return true;
    }

    if (
      lastChild.nodeType === Node.ELEMENT_NODE &&
      this.textBlockSplitter.splitTextBlock(lastChild as HTMLElement, targetInner, page)
    ) {
      return true;
    }

    if (getMeaningfulChildren(sourceInner).length <= 1) {
      return false;
    }

    this.prepareNodeForPage(lastChild, targetPage);
    targetInner.insertBefore(lastChild, targetInner.firstChild);
    return true;
  }

  private moveMeasuredTextOverflow(
    sourceInner: HTMLElement, targetInner: HTMLElement, page: HTMLElement
  ): boolean {
    const bounds = getPageContentBounds(sourceInner);
    const children = getMeaningfulChildren(sourceInner);
    const whole: HTMLElement[] = [];
    let partial: HTMLElement | undefined;
    // Read the existing layout first. Measuring after moving each column and
    // splitting its paragraph forces several document layouts per page.
    for (let index = children.length - 1; index >= 0; index--) {
      const node = children[index];
      if (!(node instanceof HTMLElement) ||
          !node.classList.contains("hwe-text-flow-column") ||
          node.getAttribute("data-hwe-generated-wrapper") !== "true" ||
          node.children.length !== 1 || node.firstElementChild?.tagName !== "P" ||
          node.querySelector(`${FIGURE_IMAGE_SELECTOR}, table, svg, [data-hwe-keep-with-next]`)) return false;
      const rect = node.getBoundingClientRect();
      if (rect.height <= 0) return false;
      if (rect.top >= bounds.bottom) {
        whole.unshift(node);
        continue;
      }
      if (rect.bottom > bounds.bottom + bounds.scale) partial = node;
      break;
    }
    if (!partial && whole.length === 0) return false;
    const fragment = document.createDocumentFragment();
    if (partial) {
      const tail = this.textBlockSplitter.extractMeasuredOverflow(partial.firstElementChild as HTMLElement, page);
      if (!tail) return false;
      ensureFlowIdentity(partial, CONTAINER_FLOW_ID);
      const continuation = partial.cloneNode(false) as HTMLElement;
      continuation.appendChild(tail);
      fragment.appendChild(continuation);
      if (isEmptyNode(partial, false)) partial.remove();
    }
    whole.forEach((node) => fragment.appendChild(node));
    // Both pages are invalidated together; resolveOverflow verifies the source
    // afterwards and retains its general fallback for unusual paragraph layout.
    targetInner.insertBefore(fragment, targetInner.firstChild);
    return true;
  }

  private splitOversizedTitleGroup(
    group: HTMLElement,
    targetInner: HTMLElement,
    page: HTMLElement
  ): boolean {
    const paragraphContainer = group.lastElementChild as HTMLElement | null;
    const paragraph = paragraphContainer && this.keepTogetherController.getFlowTextBlock(paragraphContainer);
    if (!paragraphContainer || !paragraph) return false;

    // Clone only the paragraph's container path, preserving its text width and flow identities.
    let source = paragraphContainer;
    let continuation: HTMLElement | null = null;
    let target: HTMLElement = targetInner;
    while (source !== paragraph) {
      ensureFlowIdentity(source, CONTAINER_FLOW_ID);
      const clone = source.cloneNode(false) as HTMLElement;
      if (!continuation) {
        continuation = clone;
        targetInner.insertBefore(clone, targetInner.firstChild);
      } else {
        target.appendChild(clone);
      }
      target = clone;
      source = source.firstElementChild as HTMLElement;
    }

    const moved = this.textBlockSplitter.splitTextBlock(paragraph, target, page);
    if (!moved) {
      continuation?.remove();
      return false;
    }
    if (!paragraph.parentNode) {
      // The headings leave no room even for the paragraph's first line.
      if (paragraphContainer !== paragraph) paragraphContainer.remove();
      hweDebugLog("paginator.titleGroup.noRoomForParagraph", {});
    }
    return true;
  }

  private shouldMoveTextBlockWhole(
    element: HTMLElement,
    sourceInner: HTMLElement,
    page: HTMLElement
  ): boolean {
    return (
      isSplittableTextBlock(element) &&
      getMeaningfulChildren(sourceInner).length > 1 &&
      this.elementFitsOnFreshPage(element, page)
    );
  }

  private compactPages(): void {
    let index = 0;

    while (index < this.pages.length - 1) {
      const currentInner = getInner(this.pages[index]);
      const nextInner = getInner(this.pages[index + 1]);
      if (!currentInner || !nextInner) {
        index++;
        continue;
      }

      let movedAny = false;
      let safety = 0;

      while (safety++ < 100) {
        const candidates = this.takeCompactCandidates(nextInner);
        if (candidates.length === 0) break;
        if (this.shouldRespectUserBlankBarrier(currentInner, candidates)) {
          break;
        }
        if (this.shouldKeepImageCandidateOnFreshPage(candidates)) {
          break;
        }

        const nextReference = candidates[candidates.length - 1].nextSibling;
        candidates.forEach((candidate) => this.prepareNodeForPage(candidate, this.pages[index]));
        candidates.forEach((candidate) => currentInner.appendChild(candidate));
        this.fitImagesToAvailableSpace(this.pages[index]);

        if (pageOverflows(this.pages[index])) {
          const compactedTable = this.splitCompactedTableIntoNextPage(
            candidates,
            currentInner,
            nextInner,
            this.pages[index]
          );
          if (compactedTable) {
            movedAny = true;
            continue;
          }

          candidates.forEach((candidate) => this.prepareNodeForPage(candidate, this.pages[index + 1]));
          candidates.forEach((candidate) => nextInner.insertBefore(candidate, nextReference));
          break;
        }

        movedAny = true;
      }

      if (!movedAny) index++;
    }

    this.removeEmptyPages();
  }

  private endsWithUserBlankBlock(container: HTMLElement): boolean {
    const children = getMeaningfulChildren(container);
    const lastChild = children[children.length - 1];
    if (!lastChild || lastChild.nodeType !== Node.ELEMENT_NODE) return false;

    const element = lastChild as HTMLElement;
    return (
      element.getAttribute("data-hwe-user-blank") === "true" &&
      isEditableBlankBlock(element)
    );
  }

  private shouldRespectUserBlankBarrier(container: HTMLElement, candidates: ChildNode[]): boolean {
    return (
      this.endsWithUserBlankBlock(container) ||
      this.endsWithManualPageBreak(container) ||
      candidates.some((node) => this.isUserBlankBlock(node) || isManualPageBreak(node))
    );
  }

  private takeCompactCandidates(nextInner: HTMLElement): ChildNode[] {
    const first = this.getFirstMeaningfulChild(nextInner);
    if (!first) return [];
    if (this.isUserBlankBlock(first) || isManualPageBreak(first)) return [];

    const candidates = [first];
    if (
      first.nodeType === Node.ELEMENT_NODE &&
      (first as HTMLElement).getAttribute("data-hwe-keep-with-next") === "true"
    ) {
      const next = this.getNextMeaningfulSibling(first);
      if (next && this.isKeepWithNextTarget(next)) {
        candidates.push(next);
      }
    }

    return candidates;
  }

  private shouldKeepImageCandidateOnFreshPage(candidates: ChildNode[]): boolean {
    return candidates.some((candidate) => {
      if (candidate.nodeType !== Node.ELEMENT_NODE) return false;

      const element = candidate as HTMLElement;
      return (
        element.matches(FIGURE_IMAGE_SELECTOR) ||
        !!element.querySelector(`${FIGURE_IMAGE_SELECTOR}, figure, video, canvas, svg`)
      );
    });
  }

  private splitCompactedTableIntoNextPage(
    candidates: ChildNode[],
    currentInner: HTMLElement,
    nextInner: HTMLElement,
    currentPage: HTMLElement
  ): boolean {
    if (candidates.length !== 1 || !isTableElement(candidates[0])) return false;

    const table = candidates[0] as HTMLElement;
    if (
      !this.tablePaginator.splitTable(table, nextInner, currentPage, {
        getContentLimitBottom: (inner) => getContentLimitBottom(inner),
        getInner: (page) => getInner(page),
      })
    ) {
      return false;
    }

    if (pageOverflows(currentPage)) {
      const firstFragment = nextInner.firstChild;
      if (firstFragment && isTableElement(firstFragment)) {
        this.mergeTableRows(table, firstFragment as HTMLElement);
      }
      nextInner.insertBefore(table, nextInner.firstChild);
      return false;
    }

    if (!this.getFirstMeaningfulChild(currentInner)) {
      table.remove();
      return false;
    }

    return true;
  }

  private getOrCreateNextPage(afterIndex: number): HTMLElement {
    const existingPage = this.pages[afterIndex + 1];
    if (existingPage) return existingPage;

    const previousPage = this.pages[afterIndex] ?? null;
    const newPage = this.pageFactory("");
    this.pages.splice(afterIndex + 1, 0, newPage);
    if (this.onPageCreated) {
      this.onPageCreated(newPage, previousPage);
    } else {
      this.onPagesChanged(this.pages);
    }
    return newPage;
  }

  private removePage(index: number): void {
    const page = this.pages[index];
    if (!page) return;

    const previous = page.previousElementSibling;
    const next = page.nextElementSibling;

    if (previous?.classList.contains("hwe-page-divider")) {
      previous.remove();
    } else if (next?.classList.contains("hwe-page-divider")) {
      next.remove();
    }

    page.remove();
    this.pages.splice(index, 1);
  }

  private removeEmptyPages(): void {
    this.pages.forEach((page) => {
      const inner = getInner(page);
      if (inner) this.mergeFlowFragments(Array.from(inner.childNodes));
    });
    if (this.pages.length <= 1) {
      this.ensureSinglePageHasEditableBlank();
      return;
    }

    for (let index = this.pages.length - 1; index >= 0; index--) {
      const page = this.pages[index];
      const inner = getInner(page);
      if (inner && !this.getFirstMeaningfulChild(inner)) {
        this.removePage(index);
      }
    }

    if (this.pages.length === 0) {
      this.pages.push(this.pageFactory("<p><br></p>"));
    }

    this.ensureSinglePageHasEditableBlank();
  }

  private ensureSinglePageHasEditableBlank(): void {
    if (this.pages.length !== 1) return;

    const inner = getInner(this.pages[0]);
    if (!inner || inner.childNodes.length > 0) return;

    inner.innerHTML = "<p><br></p>";
  }

  private trimLeadingBlankBlocksFromContinuationPages(): void {
    this.pages.slice(1).forEach((page) => {
      const inner = getInner(page);
      if (!inner) return;

      let firstChild = inner.firstChild;
      while (firstChild && this.isLeadingPaginationBlank(firstChild)) {
        firstChild.remove();
        firstChild = inner.firstChild;
      }
    });
  }

  private isLeadingPaginationBlank(node: ChildNode): boolean {
    if (node.nodeType === Node.TEXT_NODE) {
      return (node.textContent ?? "").replace(/\u00a0/g, " ").trim() === "";
    }

    if (node.nodeType !== Node.ELEMENT_NODE) return false;

    const element = node as HTMLElement;
    if (isManualPageBreak(element)) return false;
    if (element.hasAttribute("data-hwe-user-blank")) return false;

    return isEditableBlankBlock(element);
  }

  private describeNode(node: ChildNode | null): unknown {
    if (!node) return null;
    if (node.nodeType === Node.TEXT_NODE) {
      return {
        text: (node.textContent ?? "").replace(/\s+/g, " ").trim().slice(0, 80),
        type: "text",
      };
    }
    if (node.nodeType !== Node.ELEMENT_NODE) {
      return { type: `node-${node.nodeType}` };
    }

    const element = node as HTMLElement;
    return {
      blank: element.getAttribute("data-hwe-user-blank") === "true",
      manualPageBreak: isManualPageBreak(element),
      className: element.getAttribute("class") ?? "",
      tagName: element.tagName,
      text: (element.textContent ?? "").replace(/\s+/g, " ").trim().slice(0, 80),
    };
  }

  private isUserBlankBlock(node: ChildNode | null | undefined): boolean {
    return (
      !!node &&
      node.nodeType === Node.ELEMENT_NODE &&
      (node as HTMLElement).getAttribute("data-hwe-user-blank") === "true" &&
      isEditableBlankBlock(node as HTMLElement)
    );
  }

  private endsWithManualPageBreak(container: HTMLElement): boolean {
    const children = getMeaningfulChildren(container);
    const lastChild = children[children.length - 1];
    return isManualPageBreak(lastChild);
  }

  private getLastMeaningfulChild(container: HTMLElement): ChildNode | null {
    const children = getMeaningfulChildren(container);
    if (children.length > 1) return children[children.length - 1];

    const onlyChild = children[0];
    if (
      onlyChild?.nodeType === Node.ELEMENT_NODE &&
      ((onlyChild as HTMLElement).tagName === "TABLE" ||
        this.keepTogetherController.isKeepTogetherGroup(onlyChild as HTMLElement) ||
        isTableFlowWrapper(onlyChild as HTMLElement) ||
        this.isSplittableContainer(onlyChild as HTMLElement) ||
        isSplittableTextBlock(onlyChild as HTMLElement))
    ) {
      return onlyChild;
    }

    return null;
  }

  private getFirstMeaningfulChild(container: HTMLElement): ChildNode | null {
    return getMeaningfulChildren(container)[0] ?? null;
  }

  private detachPreviousKeepWithNext(container: HTMLElement, node: ChildNode): ChildNode | null {
    const previous = this.getPreviousMeaningfulSibling(node);
    if (!previous || previous.nodeType !== Node.ELEMENT_NODE) return null;

    const element = previous as HTMLElement;
    if (element.getAttribute("data-hwe-keep-with-next") !== "true") return null;
    if (!this.isKeepWithNextTarget(node)) return null;

    container.removeChild(element);
    return element;
  }

  private getPreviousMeaningfulSibling(node: ChildNode): ChildNode | null {
    let previous = node.previousSibling;
    while (previous && isEmptyNode(previous)) {
      previous = previous.previousSibling;
    }

    return previous;
  }

  private getNextMeaningfulSibling(node: ChildNode): ChildNode | null {
    let next = node.nextSibling;
    while (next && isEmptyNode(next)) {
      next = next.nextSibling;
    }

    return next;
  }

  private isKeepWithNextTarget(node: ChildNode): boolean {
    if (node.nodeType !== Node.ELEMENT_NODE) return false;

    return ["IMG", "TABLE", "FIGURE", "VIDEO", "CANVAS", "SVG"].includes(
      (node as HTMLElement).tagName
    );
  }

  private fitImagesToAvailableSpace(page: HTMLElement): boolean {
    const inner = getInner(page);
    if (!inner) return false;

    const bounds = getPageContentBounds(inner);
    let changed = false;

    inner.querySelectorAll<HTMLImageElement>(FIGURE_IMAGE_SELECTOR).forEach((image) => {
      const imageTop = image.getBoundingClientRect().top;
      const availableHeight = Math.floor((bounds.bottom - imageTop) / bounds.scale);
      if (availableHeight < 120) return;

      const currentMaxHeight = parseFloat(image.style.maxHeight || "0");
      if (
        Math.abs(currentMaxHeight - availableHeight) < 1 &&
        image.style.maxWidth === "100%" &&
        image.style.height === "auto"
      ) {
        return;
      }

      image.style.maxWidth = "100%";
      image.style.maxHeight = `${availableHeight}px`;
      image.setAttribute(AUTO_IMAGE_MAX_HEIGHT, image.style.maxHeight);
      image.style.height = "auto";
      image.style.objectFit = "contain";
      changed = true;
    });

    return changed;
  }

  private splitOrUnwrapSplittableContainer(
    element: HTMLElement,
    targetInner: HTMLElement,
    page: HTMLElement
  ): boolean {
    if (!this.isSplittableContainer(element) || !element.parentNode) return false;
    const inner = getInner(page);
    if (inner) {
      const bounds = getPageContentBounds(inner);
      const rect = element.getBoundingClientRect();
      if (rect.height > 0 && rect.top >= bounds.bottom) {
        targetInner.insertBefore(element, targetInner.firstChild);
        return true;
      }
    }
    if (shouldPreserveContainerShell(element)) {
      return this.splitContainerPreservingShell(element, targetInner, page);
    }

    const parent = element.parentNode;
    while (element.firstChild) {
      parent.insertBefore(element.firstChild, element);
    }
    parent.removeChild(element);
    return true;
  }

  private splitContainerPreservingShell(
    container: HTMLElement,
    targetInner: HTMLElement,
    page: HTMLElement
  ): boolean {
    const startedAt = performance.now();
    ensureFlowIdentity(container, CONTAINER_FLOW_ID);
    const overflowContainer = container.cloneNode(false) as HTMLElement;

    let movedAny = false;
    let safety = 0;

    while (pageOverflows(page) && safety++ < 300) {
      if (performance.now() - startedAt > Paginator.MAX_SPLIT_MS) {
        hweDebugLog("paginator.splitContainerPreservingShell.timeBudgetExceeded", {
          elapsedMs: Math.round((performance.now() - startedAt) * 100) / 100,
          movedAny,
          tagName: container.tagName,
        });
        break;
      }

      const child = this.getLastMeaningfulChild(container) ?? container.lastChild;
      if (!child) break;

      if (
        child.nodeType === Node.ELEMENT_NODE &&
        isTableElement(child) &&
        this.tablePaginator.splitTable(child as HTMLElement, overflowContainer, page, {
          getContentLimitBottom: (inner) => getContentLimitBottom(inner),
          getInner: (currentPage) => getInner(currentPage),
        })
      ) {
        movedAny = true;
        continue;
      }

      if (
        child.nodeType === Node.ELEMENT_NODE &&
        this.textBlockSplitter.splitTextBlock(child as HTMLElement, overflowContainer, page)
      ) {
        movedAny = true;
        continue;
      }

      this.prepareNodeForPage(child, targetInner.closest<HTMLElement>(".hwe-page") ?? page);
      overflowContainer.insertBefore(child, overflowContainer.firstChild);
      movedAny = true;

      if (isEmptyNode(container, false)) {
        container.remove();
        break;
      }
    }

    if (!movedAny || isEmptyNode(overflowContainer, false)) {
      overflowContainer.remove();
      return false;
    }

    // Build the continuation off-document. Empty intermediate shells otherwise
    // invalidate the following page before every measurement of the source page.
    targetInner.insertBefore(overflowContainer, targetInner.firstChild);
    return true;
  }

  private isSplittableContainer(element: HTMLElement): boolean {
    return isFlowSplittableContainer(
      element,
      (candidate) => this.keepTogetherController.isKeepTogetherGroup(candidate)
    );
  }
}
