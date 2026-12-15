// Ingot: reads the parts with the JSZip Ingot already bundles, instead of the original's own zip reader.
import JSZip from "jszip";

const MAX_PART = 200 * 1024 * 1024;

/** Read every XML / rels part into memory (text). Other parts (images…) are only listed. */
export async function openZip(buf: Uint8Array): Promise<{ names: string[]; files: Map<string, string>; sizes: Map<string, number> }> {
  const zip = await JSZip.loadAsync(buf);
  const files = new Map<string, string>(), sizes = new Map<string, number>(), names: string[] = [];
  for (const e of Object.values(zip.files)) {
    if (e.dir) continue;
    names.push(e.name);
    if (!/\.(xml|rels)$/i.test(e.name)) continue;
    const text = await e.async("string");
    sizes.set(e.name, text.length);
    if (text.length <= MAX_PART) files.set(e.name, text);
  }
  return { names, files, sizes };
}
