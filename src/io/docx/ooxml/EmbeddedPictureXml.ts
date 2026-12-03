import { attr, children, parseXml } from "./XmlQuery";
import { escapeXml } from "./XmlEscape";

const VML = "urn:schemas-microsoft-com:vml";
const OFFICE = "urn:schemas-microsoft-com:office:office";
const REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";

export function embeddedPictureNodes(element: Element, fallback = false) {
  const only = (name: string, namespace: string) =>
    Array.from(element.children).filter((child) => child.localName === name && child.namespaceURI === namespace);
  const [shape, extraShape] = [...only("shape", VML), ...only("rect", VML)];
  const [object, extraObject] = only("OLEObject", OFFICE);
  if (!shape || extraShape || !object || extraObject || attr(object, "Type") !== "Embed") return undefined;
  if (element.children.length !== 2 + only("shapetype", VML).length) return undefined;
  if (!fallback && /(?:^|;)\s*position\s*:\s*absolute/i.test(attr(shape, "style") ?? "")) return undefined;
  const [preview, extraPreview] = Array.from(shape.children).filter(
    (child) => child.localName === "imagedata" && child.namespaceURI === VML,
  );
  if (!preview || extraPreview || children(shape, "v:textbox").length) return undefined;
  const previewId = preview.getAttributeNS(REL, "id") ?? preview.getAttribute("r:id");
  const objectId = object.getAttributeNS(REL, "id") ?? object.getAttribute("r:id");
  if (!previewId || !objectId) return undefined;
  return { preview, previewId, object, objectId };
}

export function rewriteEmbeddedPicture(xml: string, previewId: string, objectId: string): string | undefined {
  const element = parseXml(xml).documentElement;
  const nodes = embeddedPictureNodes(element, true);
  if (!nodes) return undefined;
  for (const [node, id] of [[nodes.preview, previewId], [nodes.object, objectId]] as const) {
    node.removeAttributeNS(REL, "id");
    node.removeAttribute("r:id");
    node.setAttributeNS(REL, "r:id", id);
  }
  return serializeEmbeddedPicture(element);
}

export function serializeEmbeddedPicture(element: Element): string {
  const bindings = new Map<string, string>();
  // The fallback can move to a new paragraph or DOCX part with different namespace declarations.
  for (let ancestor: Element | null = element; ancestor; ancestor = ancestor.parentElement) {
    for (const attr of Array.from(ancestor.attributes)) {
      if ((attr.name === "xmlns" || attr.name.startsWith("xmlns:")) && !bindings.has(attr.name)) {
        bindings.set(attr.name, attr.value);
      }
    }
  }
  return serializeElement(element, bindings);
}

function serializeElement(element: Element, inherited = new Map<string, string>()): string {
  for (const attr of Array.from(element.attributes)) {
    inherited.set(attr.name, attr.value);
  }
  const attrs = Array.from(inherited, ([name, value]) => ` ${name}="${escapeXml(value)}"`).join("");
  const content = Array.from(element.childNodes, (child) => {
    if (child.nodeType === Node.ELEMENT_NODE) return serializeElement(child as Element);
    if (child.nodeType === Node.TEXT_NODE || child.nodeType === Node.CDATA_SECTION_NODE) {
      return escapeXml(child.nodeValue ?? "");
    }
    return "";
  }).join("");
  return content ? `<${element.tagName}${attrs}>${content}</${element.tagName}>` : `<${element.tagName}${attrs}/>`;
}
