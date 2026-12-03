function normalize(path: string): string {
  return path.replace(/\\/g, "/").replace(/^\//, "");
}

/** 将内部关系目标解析为包根下的路径。 */
export function resolvePartTarget(sourcePart: string, target: string): string | undefined {
  const directory = sourcePart.slice(0, sourcePart.lastIndexOf("/") + 1);
  const path = target.startsWith("/") ? target : directory + target;
  const segments: string[] = [];
  for (const segment of path.split("/")) {
    if (segment === "." || !segment) continue;
    if (segment === "..") {
      if (!segments.length) return undefined;
      segments.pop();
    } else {
      segments.push(segment);
    }
  }
  return segments.length ? segments.join("/") : undefined;
}

/** word/header1.xml → word/_rels/header1.xml.rels */
export function relsPathFor(partPath: string): string {
  const path = normalize(partPath);
  const slash = path.lastIndexOf("/");
  const dir = slash >= 0 ? path.slice(0, slash) : "";
  const file = slash >= 0 ? path.slice(slash + 1) : path;
  return dir ? `${dir}/_rels/${file}.rels` : `_rels/${file}.rels`;
}
