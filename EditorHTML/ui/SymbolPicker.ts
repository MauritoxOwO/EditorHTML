import { DOCUMENT_SYMBOLS, DocumentSymbol, QUICK_SYMBOLS, SYMBOL_CATEGORIES } from "./SymbolCatalog";

function searchText(value: string): string {
  return value.normalize("NFD").replace(/[\u0300-\u036f]/g, "").toLowerCase().trim();
}

function symbolCode(character: string): string {
  return character.codePointAt(0)!.toString(16).toUpperCase().padStart(4, "0");
}

function symbolDescription([character, name]: DocumentSymbol): string {
  return name + " (U+" + symbolCode(character) + ")" +
    (character === "\u00a0" ? " como en 25\u00a0°C" : "");
}

export class SymbolPicker {
  private readonly trigger = document.createElement("button");
  private readonly panel = document.createElement("div");
  private readonly heading = document.createElement("strong");
  private readonly filters = document.createElement("div");
  private readonly search = document.createElement("input");
  private readonly category = document.createElement("select");
  private readonly grid = document.createElement("div");
  private readonly result = document.createElement("div");
  private readonly more = document.createElement("button");
  private readonly recent: string[] = [];
  private insert: ((character: string) => boolean) | null = null;
  private positionListeners: AbortController | null = null;

  constructor(private readonly prepareInsertion: () => ((character: string) => boolean) | null) {}

  get isOpen(): boolean {
    return this.panel.matches(":popover-open");
  }

  build(): HTMLElement {
    this.trigger.type = "button";
    this.trigger.textContent = "Ω";
    this.trigger.title = "Insertar símbolo";
    this.trigger.setAttribute("aria-label", this.trigger.title);
    this.trigger.setAttribute("aria-haspopup", "dialog");
    this.trigger.setAttribute("aria-expanded", "false");
    this.trigger.popoverTargetElement = this.panel;
    this.trigger.addEventListener("click", (event) => {
      event.preventDefault();
      if (this.isOpen) this.close();
      else this.open();
    });

    this.panel.className = "hwe-symbol-picker";
    this.panel.popover = "auto";
    this.panel.setAttribute("role", "dialog");
    this.panel.setAttribute("aria-label", "Insertar símbolo");
    this.panel.addEventListener("beforetoggle", (event) => {
      if ((event as ToggleEvent).newState !== "closed") return;
      this.trigger.setAttribute("aria-expanded", "false");
      this.positionListeners?.abort();
      this.positionListeners = null;
      this.insert = null;
    });
    this.panel.addEventListener("keydown", (event) => {
      if (event.key !== "Escape" || event.isComposing) return;
      event.preventDefault();
      event.stopPropagation();
      this.close();
    });
    this.panel.addEventListener("focusout", (event) => {
      const next = event.relatedTarget;
      if (next instanceof Node && next !== this.trigger && !this.panel.contains(next)) this.close();
    });

    const header = document.createElement("div");
    header.className = "hwe-symbol-picker-header";
    const close = document.createElement("button");
    close.type = "button";
    close.textContent = "×";
    close.title = "Cerrar selector de símbolos";
    close.setAttribute("aria-label", close.title);
    close.addEventListener("click", () => this.close());
    header.append(this.heading, close);

    this.filters.className = "hwe-symbol-picker-filters";
    this.search.type = "search";
    this.search.placeholder = "Buscar por nombre o código";
    this.search.setAttribute("aria-label", "Buscar símbolos");
    this.search.addEventListener("input", () => this.refresh());
    this.search.addEventListener("keydown", (event) => {
      if (event.key !== "Enter" || event.isComposing || this.grid.childElementCount !== 1) return;
      event.preventDefault();
      this.grid.querySelector("button")?.click();
    });
    this.category.setAttribute("aria-label", "Categoría de símbolos");
    this.category.add(new Option("Todas las categorías", ""));
    Object.keys(SYMBOL_CATEGORIES).forEach((category) => this.category.add(new Option(category, category)));
    this.category.addEventListener("change", () => this.refresh());
    this.filters.append(this.search, this.category);

    this.grid.className = "hwe-symbol-picker-grid";
    this.result.className = "hwe-symbol-picker-result";
    this.result.setAttribute("role", "status");

    this.more.type = "button";
    this.more.className = "hwe-symbol-picker-more";
    this.more.textContent = "Más símbolos…";
    this.more.addEventListener("click", () => {
      this.filters.hidden = false;
      this.heading.textContent = "Más símbolos";
      this.refresh();
      this.search.focus({ preventScroll: true });
      this.more.hidden = true;
      this.position();
    });

    this.panel.append(header, this.filters, this.grid, this.result, this.more);
    const group = document.createElement("span");
    group.append(this.trigger, this.panel);
    return group;
  }

  close(): void {
    if (this.isOpen) this.panel.hidePopover();
  }

  private open(): void {
    this.insert = this.prepareInsertion();
    if (!this.insert) return;
    this.search.value = "";
    this.category.value = "";
    this.filters.hidden = true;
    this.more.hidden = false;
    this.heading.textContent = "Acceso rápido";
    this.refresh();
    this.trigger.focus({ preventScroll: true });
    this.panel.showPopover();
    this.trigger.setAttribute("aria-expanded", "true");
    this.position();
    this.grid.querySelector("button")?.focus({ preventScroll: true });

    this.positionListeners = new AbortController();
    const { signal } = this.positionListeners;
    window.addEventListener("resize", this.position, { signal });
    window.addEventListener("scroll", this.position, { capture: true, signal });
  }

  private refresh(): void {
    const query = searchText(this.search.value);
    const terms = query.split(/\s+/);
    const quickCharacters = [...new Set([...this.recent, ...QUICK_SYMBOLS])].slice(0, QUICK_SYMBOLS.length);
    const entries = this.filters.hidden
      ? quickCharacters.map((character) => DOCUMENT_SYMBOLS.find((entry) => entry[0] === character)!)
      : (SYMBOL_CATEGORIES[this.category.value] ?? DOCUMENT_SYMBOLS).filter(([character, name, keywords]) => {
        const searchable = searchText([name, keywords ?? "", character].join(" "));
        const code = symbolCode(character).toLowerCase();
        return query === "u+" + code || query === code || terms.every((term) => searchable.includes(term));
      });
    this.grid.replaceChildren(...entries.map((entry) => this.makeSymbolButton(entry)));
    this.result.textContent = this.filters.hidden ? "" :
      entries.length === 0 ? "No se encontraron símbolos." :
        entries.length === 1 ? symbolDescription(entries[0]) : entries.length + " símbolos";
    this.grid.scrollTop = 0;
    if (this.isOpen) this.position();
  }

  private makeSymbolButton(entry: DocumentSymbol): HTMLButtonElement {
    const [character, name] = entry;
    const button = document.createElement("button");
    button.type = "button";
    button.textContent = character === "\u00a0" ? "⍽" : character;
    button.title = symbolDescription(entry);
    button.setAttribute("aria-label", name);
    button.addEventListener("click", () => {
      const insert = this.insert;
      this.close();
      if (!insert?.(character)) return;
      const index = this.recent.indexOf(character);
      if (index !== -1) this.recent.splice(index, 1);
      this.recent.unshift(character);
      if (this.recent.length > QUICK_SYMBOLS.length) this.recent.pop();
    });
    return button;
  }

  private readonly position = (): void => {
    const anchor = this.trigger.getBoundingClientRect();
    const panel = this.panel.getBoundingClientRect();
    const viewport = document.documentElement;
    const gap = 6;
    const margin = 8;
    const below = anchor.bottom + gap;
    const above = anchor.top - panel.height - gap;
    const top = below + panel.height > viewport.clientHeight - margin && above >= margin ? above : below;
    this.panel.style.left = Math.max(margin, Math.min(anchor.left, viewport.clientWidth - panel.width - margin)) + "px";
    this.panel.style.top = Math.max(margin, Math.min(top, viewport.clientHeight - panel.height - margin)) + "px";
  };
}
