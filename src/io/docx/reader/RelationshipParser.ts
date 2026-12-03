import { resolvePartTarget } from "../ooxml/PartPath";
import { attr, children, parseXml } from "../ooxml/XmlQuery";

export interface PartRelationships {
  byId: Map<string, string>;
  byType: Map<string, string>;
}

export class RelationshipParser {
  parse(xml: string | undefined, sourcePart = ""): PartRelationships {
    const byId = new Map<string, string>();
    const byType = new Map<string, string>();
    if (!xml) return { byId, byType };
    const doc = parseXml(xml);
    for (const item of children(doc.documentElement, "Relationship")) {
      const id = attr(item, "Id");
      const target = attr(item, "Target");
      const type = attr(item, "Type");
      if (!id || !target) continue;
      if (attr(item, "TargetMode") === "External" || /^[a-z][a-z0-9+.-]*:/i.test(target)) {
        byId.set(id, target);
        continue;
      }
      const path = resolvePartTarget(sourcePart, target);
      if (path) {
        byId.set(id, "/" + path);
        if (type) {
          const suffix = type.slice(type.lastIndexOf("/") + 1);
          if (!byType.has(suffix)) byType.set(suffix, path);
        }
      }
    }
    return { byId, byType };
  }
}
