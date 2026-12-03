const MC = "http://schemas.openxmlformats.org/markup-compatibility/2006";
const SUPPORTED = new Set([
  "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
  "http://purl.oclc.org/ooxml/wordprocessingml/main",
  "http://schemas.openxmlformats.org/drawingml/2006/main",
  "http://purl.oclc.org/ooxml/drawingml/main",
  "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
  "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing",
  "http://schemas.openxmlformats.org/drawingml/2006/picture",
  "http://purl.oclc.org/ooxml/drawingml/picture",
  "http://schemas.openxmlformats.org/officeDocument/2006/math",
  "http://purl.oclc.org/ooxml/officeDocument/math",
  "http://schemas.microsoft.com/office/word/2010/wordprocessingShape",
  "http://schemas.microsoft.com/office/drawing/2016/SVG/main",
  "urn:schemas-microsoft-com:vml",
]);

function resolvePrefix(element: Element, prefix: string): string | undefined {
  // Consult the declaration closest to the compatibility attribute.
  for (let scope: Element | null = element; scope; scope = scope.parentElement) {
    const declared = scope.getAttribute(prefix ? `xmlns:${prefix}` : "xmlns");
    if (declared !== null) return declared || undefined;
  }
  return undefined;
}

function mcAttribute(element: Element, name: string): string | null {
  const direct = element.getAttributeNS(MC, name);
  if (direct !== null) return direct;
  for (const attribute of Array.from(element.attributes)) {
    const at = attribute.name.indexOf(":");
    if (at > 0 && attribute.name.slice(at + 1) === name && resolvePrefix(element, attribute.name.slice(0, at)) === MC) {
      return attribute.value;
    }
  }
  return null;
}

function names(value: string | null): string[] {
  return value?.trim().split(/\s+/).filter(Boolean) ?? [];
}

export function compatibleBranch(alternate: Element): Element | undefined {
  let fallback: Element | undefined;
  for (const child of Array.from(alternate.children)) {
    if (child.namespaceURI !== MC) continue;
    if (child.localName === "Fallback") fallback ??= child;
    if (child.localName !== "Choice") continue;
    const required = names(child.getAttribute("Requires"));
    if (required.length && required.every((prefix) => {
      const uri = resolvePrefix(child, prefix);
      return uri !== undefined && SUPPORTED.has(uri);
    })) return child;
  }
  return fallback;
}

interface Scope {
  ignorable: Set<string>;
  process: Set<string>;
}

const scopes = new WeakMap<Element, Scope>();
const emptyScope: Scope = { ignorable: new Set(), process: new Set() };

function scopeOf(element: Element): Scope {
  const saved = scopes.get(element);
  if (saved) return saved;
  const inherited = element.parentElement ? scopeOf(element.parentElement) : emptyScope;
  const ignorable = names(mcAttribute(element, "Ignorable"));
  const process = names(mcAttribute(element, "ProcessContent"));
  if (!ignorable.length && !process.length) {
    scopes.set(element, inherited);
    return inherited;
  }
  const scope = { ignorable: new Set(inherited.ignorable), process: new Set(inherited.process) };
  for (const prefix of ignorable) {
    const uri = resolvePrefix(element, prefix);
    if (uri) scope.ignorable.add(uri);
  }
  for (const name of process) {
    const match = /^([^:]+):(.+)$/.exec(name);
    if (!match) continue;
    const uri = resolvePrefix(element, match[1]);
    if (uri) scope.process.add(`${uri}\0${match[2]}`);
  }
  scopes.set(element, scope);
  return scope;
}

/** Resolve a branch for layout without reparenting nodes and losing namespace declarations. */
export function markupChildren(parent: Element, keepDrawingAlternates = false): Element[] {
  const result: Element[] = [];
  for (const child of Array.from(parent.children)) {
    const uri = child.namespaceURI;
    if (uri === MC && child.localName === "AlternateContent") {
      const branch = compatibleBranch(child);
      if (branch && keepDrawingAlternates && markupChildren(branch).some((node) =>
        node.localName === "drawing" || node.localName === "pict" || node.localName === "object")) {
        result.push(child);
      } else if (branch) {
        result.push(...markupChildren(branch));
      }
    } else if (uri && !SUPPORTED.has(uri) && scopeOf(child).ignorable.has(uri)) {
      const process = scopeOf(child).process;
      if (process.has(`${uri}\0${child.localName}`) || process.has(`${uri}\0*`)) result.push(...markupChildren(child));
    } else {
      result.push(child);
    }
  }
  return result;
}
