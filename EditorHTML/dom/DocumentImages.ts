import { AUTO_IMAGE_MAX_HEIGHT } from "../pagination/FlowIdentity";

const PAGE_BACKGROUND_ATTR = "data-hwe-page-background";
export const PAGE_BACKGROUND_SELECTOR = `img[${PAGE_BACKGROUND_ATTR}='true']`;
export const INLINE_IMAGE_CLASS = "hwe-image-inline";
export const PROTECTED_IMAGE_SELECTOR = `${PAGE_BACKGROUND_SELECTOR}, img.${INLINE_IMAGE_CLASS}`;
export const FIGURE_IMAGE_SELECTOR = `img:not([${PAGE_BACKGROUND_ATTR}='true']):not(.${INLINE_IMAGE_CLASS})`;

const ASPOSE_PAGE_ANCHOR = /(?:^|;)\s*-aw-rel-hpos\s*:\s*page\s*(?=;|$)/i;
const ASPOSE_VERTICAL_PAGE_ANCHOR = /(?:^|;)\s*-aw-rel-vpos\s*:\s*page\s*(?=;|$)/i;
const ASPOSE_NO_WRAP = /(?:^|;)\s*-aw-wrap-type\s*:\s*none\s*(?=;|$)/i;

export function normalizePageBackgroundImages(root: ParentNode): void {
  // Saved HTML carries its own positioning for readers outside the PCF.
  root.querySelectorAll(PAGE_BACKGROUND_SELECTOR).forEach((image) => image.removeAttribute("style"));

  root.querySelectorAll<HTMLSpanElement>("span[style]").forEach((wrapper) => {
    const image = wrapper.firstElementChild as HTMLImageElement | null;
    if (image?.tagName !== "IMG" || wrapper.childElementCount !== 1 || wrapper.textContent?.trim()) return;

    const css = wrapper.style;
    if (css.display !== "block" || !/^0(?:px|pt)?$/.test(css.height) || !(Number(css.zIndex) < 0)) return;

    const sourceStyle = image.getAttribute("style") ?? "";
    const asposeAnchor = css.position === "absolute" &&
      ASPOSE_PAGE_ANCHOR.test(sourceStyle) && ASPOSE_VERTICAL_PAGE_ANCHOR.test(sourceStyle) &&
      ASPOSE_NO_WRAP.test(sourceStyle);
    // Older saves have already lost the absolute position and Aspose declarations.
    const legacyAnchor = !css.position && Number(image.getAttribute("width")) >= 500 &&
      Number(image.getAttribute("height")) >= 700 && Number.parseFloat(image.style.marginTop) < 0;
    if (!asposeAnchor && !legacyAnchor) return;

    image.setAttribute(PAGE_BACKGROUND_ATTR, "true");
    image.setAttribute("title", "Marca de agua. Haz clic y pulsa Supr para quitarla.");
    image.removeAttribute("style");
    image.removeAttribute(AUTO_IMAGE_MAX_HEIGHT);
    wrapper.replaceWith(image);
  });
}
