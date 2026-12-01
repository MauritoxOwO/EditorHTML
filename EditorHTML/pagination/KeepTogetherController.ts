import { getMeaningfulChildren, isEditableBlankBlock, isManualPageBreak, isSplittableTextBlock } from "./PaginatorDom";
import { FIGURE_IMAGE_SELECTOR } from "../dom/DocumentImages";

const TITLE_GROUP_SELECTOR = "[data-hwe-title-group='true']";
const FIGURE_SELECTOR = `${FIGURE_IMAGE_SELECTOR}, figure, video, canvas, svg`;
const BLOCK_MEDIA_SELECTOR = `${FIGURE_SELECTOR}, table`;

export class KeepTogetherController {
  private readonly keepWithNextStyles = new Set<string>();

  setKeepWithNextStyles(classNames: readonly string[]): void {
    this.keepWithNextStyles.clear();
    classNames.forEach((className) => this.keepWithNextStyles.add(className));
  }

  groupFlowNodes(nodes: ChildNode[]): ChildNode[] {
    const grouped: ChildNode[] = [];
    let index = 0;

    while (index < nodes.length) {
      const current = nodes[index];
      const next = nodes[index + 1];

      const titleGroupEnd = this.findTitleGroupEnd(nodes, index);
      if (titleGroupEnd > index) {
        const group = document.createElement("div");
        group.className = "hwe-keep-together";
        group.setAttribute("data-hwe-keep-together", "true");
        group.setAttribute("data-hwe-generated-wrapper", "true");
        group.setAttribute("data-hwe-title-group", "true");
        nodes.slice(index, titleGroupEnd + 1).forEach((node) => group.appendChild(node));
        grouped.push(group);
        index = titleGroupEnd + 1;
        continue;
      }

      if (this.shouldKeepWithNext(current, next)) {
        const group = document.createElement("div");
        group.className = "hwe-keep-together";
        group.setAttribute("data-hwe-keep-together", "true");
        group.setAttribute("data-hwe-generated-wrapper", "true");

        group.appendChild(current);
        group.appendChild(next);
        grouped.push(group);
        index += 2;
        continue;
      }

      if (this.shouldSoftKeepWithTable(current, next)) {
        (current as HTMLElement).setAttribute("data-hwe-keep-with-next", "true");
      }

      grouped.push(current);
      index++;
    }

    return grouped;
  }

  unwrapGeneratedGroup(group: HTMLElement): void {
    if (!group.parentNode || !this.isKeepTogetherGroup(group)) return;

    const parent = group.parentNode;
    while (group.firstChild) {
      parent.insertBefore(group.firstChild, group);
    }
    parent.removeChild(group);
  }

  isKeepTogetherGroup(element: HTMLElement): boolean {
    return element.getAttribute("data-hwe-keep-together") === "true";
  }

  isTitleGroup(element: HTMLElement): boolean {
    return this.isKeepTogetherGroup(element) &&
      element.getAttribute("data-hwe-title-group") === "true";
  }

  needsTextRegroup(container: HTMLElement, nodes: ChildNode[]): boolean {
    const groups = Array.from(container.querySelectorAll<HTMLElement>(TITLE_GROUP_SELECTOR));
    if (groups.some((group) => {
      const children = getMeaningfulChildren(group);
      return children.length < 2 || this.findTitleGroupEnd(children, 0) !== children.length - 1;
    })) return true;

    return nodes.some((node, index) => {
      const block = this.getFlowTextBlock(node);
      const next = nodes[index + 1];
      if (!block || !this.endsWithColon(block) || !next) return false;

      const paragraph = this.getFlowTextBlock(next);
      if (!paragraph?.matches("p, div")) return false;
      const flowId = block.getAttribute("data-hwe-text-flow-id");
      if (flowId && flowId === paragraph.getAttribute("data-hwe-text-flow-id")) return false;

      return !block.closest(TITLE_GROUP_SELECTOR)?.contains(next);
    });
  }

  preserveTitleBlankBarriers(container: HTMLElement): void {
    let afterTitle = false;
    Array.from(container.childNodes).forEach((node) => {
      if (this.isFormattingWhitespace(node)) return;
      if (node.nodeType === Node.ELEMENT_NODE) {
        const element = node as HTMLElement;
        if (element.matches("div, section, article") && !isManualPageBreak(element) &&
            !element.matches("[hidden], [contenteditable='false'], [data-hwe-api-header], [data-hwe-dynamic-header], [data-hwe-runtime-page-header]")) {
          this.preserveTitleBlankBarriers(element);
        }
      }
      const block = this.getFlowTextBlock(node, true);
      if (block && isEditableBlankBlock(block)) {
        if (afterTitle) block.setAttribute("data-hwe-user-blank", "true");
        afterTitle = false;
        return;
      }
      afterTitle = !!block && !block.hasAttribute("data-hwe-user-blank") &&
        (this.isStyledTitle(block) || this.endsWithColon(block));
    });
  }

  getFlowTextBlock(node: ChildNode | undefined, includeBlank = false): HTMLElement | null {
    if (!node || node.nodeType !== Node.ELEMENT_NODE) return null;
    const element = node as HTMLElement;
    if (isManualPageBreak(element) || element.hidden ||
        element.getAttribute("contenteditable") === "false" ||
        (!includeBlank && element.hasAttribute("data-hwe-user-blank")) ||
        element.matches("[data-hwe-api-header], [data-hwe-dynamic-header], [data-hwe-runtime-page-header]")) {
      return null;
    }
    if (includeBlank && isEditableBlankBlock(element)) return element;
    if (isSplittableTextBlock(element)) return element;
    if (!element.matches("div, section, article")) return null;
    const children = Array.from(element.childNodes).filter((child) => !this.isFormattingWhitespace(child));
    return children.length === 1 ? this.getFlowTextBlock(children[0], includeBlank) : null;
  }

  private isStyledTitle(block: HTMLElement): boolean {
    const appliedStyle = block.getAttribute("data-hwe-paragraph-style");
    return appliedStyle !== null
      ? this.keepWithNextStyles.has(appliedStyle)
      : Array.from(block.classList).some((className) => this.keepWithNextStyles.has(className));
  }

  private endsWithColon(block: HTMLElement): boolean {
    return (block.textContent ?? "").trimEnd().endsWith(":");
  }

  private findTitleGroupEnd(nodes: ChildNode[], start: number): number {
    let previous = this.getFlowTextBlock(nodes[start]);
    let end = start;
    for (let index = start + 1; previous && index < nodes.length; index++) {
      const styled = this.isStyledTitle(previous);
      const colon = this.endsWithColon(previous);
      if (!styled && !colon) break;
      if (this.isFormattingWhitespace(nodes[index])) continue;

      const next = this.getFlowTextBlock(nodes[index]);
      if (!next) break;

      const nextIsStyled = this.isStyledTitle(next);
      // A colon can link directly to a paragraph that also starts the next pair.
      if (next.matches("p, div") && (colon || !nextIsStyled)) {
        end = index;
      } else if (!styled || !nextIsStyled) {
        break;
      }
      previous = next;
    }
    return end;
  }

  private isFormattingWhitespace(node: ChildNode): boolean {
    return node.nodeType === Node.COMMENT_NODE ||
      (node.nodeType === Node.TEXT_NODE && !(node.textContent ?? "").trim());
  }

  private shouldKeepWithNext(current: ChildNode | undefined, next: ChildNode | undefined): boolean {
    if (!current || !next) return false;
    if (current.nodeType !== Node.ELEMENT_NODE || next.nodeType !== Node.ELEMENT_NODE) return false;

    const currentElement = current as HTMLElement;
    const nextElement = next as HTMLElement;
    return this.isKeepWithNextTrigger(currentElement) && this.isKeepTogetherTarget(nextElement);
  }

  private shouldSoftKeepWithTable(
    current: ChildNode | undefined,
    next: ChildNode | undefined
  ): boolean {
    if (!current || !next) return false;
    if (current.nodeType !== Node.ELEMENT_NODE || next.nodeType !== Node.ELEMENT_NODE) return false;

    const currentElement = current as HTMLElement;
    const nextElement = next as HTMLElement;
    return this.isKeepWithNextTrigger(currentElement) && this.isTableTarget(nextElement);
  }

  private isKeepWithNextTrigger(element: HTMLElement): boolean {
    if (element.getAttribute("data-hwe-keep-with-next") === "true") return true;
    if (element.hasAttribute("data-hwe-user-blank")) return false;
    if (element.querySelector(BLOCK_MEDIA_SELECTOR)) return false;

    const text = (element.textContent ?? "").replace(/\u00a0/g, " ").trim();
    if (!text || text.length > 240) return false;
    if (/^H[1-6]$/.test(element.tagName)) return true;
    if (/caption|titulo|title|heading|epigrafe/i.test(element.className)) return true;
    if (element.querySelector("b, strong")) return true;

    return ["P", "DIV"].includes(element.tagName);
  }

  private isKeepTogetherTarget(element: HTMLElement): boolean {
    if (element.matches(FIGURE_SELECTOR)) {
      return true;
    }

    const meaningfulChildren = Array.from(element.children).filter((child) => {
      const text = (child.textContent ?? "").replace(/\u00a0/g, " ").trim();
      return text || child.querySelector(BLOCK_MEDIA_SELECTOR);
    });

    return (
      meaningfulChildren.length === 1 &&
      meaningfulChildren[0].matches(FIGURE_SELECTOR)
    );
  }

  private isTableTarget(element: HTMLElement): boolean {
    return !!this.getSingleTableTarget(element);
  }

  private getSingleTableTarget(element: HTMLElement): HTMLElement | null {
    if (element.tagName === "TABLE") return element;

    const meaningfulChildren = Array.from(element.children).filter((child) => {
      const text = (child.textContent ?? "").replace(/\u00a0/g, " ").trim();
      return text || child.querySelector(BLOCK_MEDIA_SELECTOR);
    });

    if (meaningfulChildren.length !== 1) return null;

    const onlyChild = meaningfulChildren[0] as HTMLElement;
    return onlyChild.tagName === "TABLE" ? onlyChild : null;
  }
}

export function unwrapGeneratedKeepTogetherGroups(root: HTMLElement): void {
  root.querySelectorAll<HTMLElement>("[data-hwe-generated-wrapper='true']").forEach((group) => {
    const parent = group.parentNode;
    if (!parent) return;

    while (group.firstChild) {
      parent.insertBefore(group.firstChild, group);
    }
    parent.removeChild(group);
  });
}
