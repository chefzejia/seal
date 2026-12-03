import { xmlAttributes } from '../docx/outline.js';
import { resolveRelationshipTarget } from '../docx/package-structure.js';
import type { SealRange } from '../docx/seal-ranges.js';
import { xmlElements } from '../docx/xml.js';
import { sha256Hex } from '../docx/zip.js';
import type { PendingRecord } from './project.js';

export function pendingFingerprint(item: PendingRecord, text: string, context: { vaultId: string | null; deadline: string }): string {
  return sha256Hex(JSON.stringify([item.draft, item.id, text, item.category, context.vaultId, context.deadline]));
}

function documentRelMap(parts: ReadonlyMap<string, Uint8Array>): Map<string, { target: string; mode?: string }> {
  const relsBytes = parts.get('word/_rels/document.xml.rels');
  const map = new Map<string, { target: string; mode?: string }>();
  if (!relsBytes) return map;
  const relsXml = new TextDecoder('utf-8', { fatal: true }).decode(relsBytes);
  for (const el of xmlElements(relsXml)) {
    if (el.name.split(':').pop() !== 'Relationship') continue;
    const attrs = xmlAttributes(relsXml, el);
    const id = attrs.get('Id');
    const target = attrs.get('Target');
    if (id && target) {
      map.set(id, { target, mode: attrs.get('TargetMode') });
    }
  }
  return map;
}

export function rangeContainsMediaObjects(documentXml: string, range: SealRange): boolean {
  const slice = documentXml.slice(range.startXml, range.endXml);
  return /<(?:a:blip|wp:extent|w:pict|w:object)\b/.test(slice);
}

export function pendingRangeFingerprintValue(
  documentXml: string,
  range: SealRange,
  parts?: ReadonlyMap<string, Uint8Array>,
): string {
  if (!rangeContainsMediaObjects(documentXml, range)) return range.text;
  const elements = xmlElements(documentXml);
  const relMap = parts ? documentRelMap(parts) : undefined;
  const partToken = (relId: string | undefined): string => {
    if (!relId || !parts || !relMap) return '';
    const rel = relMap.get(relId);
    if (!rel) return `part:${relId}:missing-rel`;
    if (rel.mode === 'External') return `part:${relId}:ext:${rel.target}`;
    let resolved: string;
    try {
      resolved = resolveRelationshipTarget('word/', rel.target);
    } catch {
      return `part:${relId}:invalid-target`;
    }
    const data = parts.get(resolved);
    return `part:${relId}:${resolved}:${data ? sha256Hex(data) : 'missing'}`;
  };
  const tokens: string[] = [];
  for (const element of elements) {
    if (element.start < range.startXml || element.end > range.endXml) continue;
    if (element.name === 'a:blip') {
      const attrs = xmlAttributes(documentXml, element);
      const embed = attrs.get('r:embed') ?? '';
      const link = attrs.get('r:link') ?? '';
      tokens.push(`blip:${embed}:${link}:${partToken(embed || undefined)}:${partToken(link || undefined)}`);
    } else if (element.name === 'wp:extent') {
      const attrs = xmlAttributes(documentXml, element);
      tokens.push(`extent:${attrs.get('cx') ?? ''}:${attrs.get('cy') ?? ''}`);
    } else if (element.name === 'w:pict' || element.name === 'w:object') {
      const objSlice = documentXml.slice(element.start, element.end);
      const relTokens = [...objSlice.matchAll(/\b(?:r:id|r:embed|r:link)\s*=\s*["']([^"']+)["']/g)]
        .map(m => partToken(m[1]))
        .filter(Boolean);
      tokens.push(relTokens.length ? `${objSlice}|${relTokens.join('|')}` : objSlice);
    }
  }
  if (tokens.length === 0) return range.text;
  const mediaDigest = `[seal-media:${sha256Hex(JSON.stringify(tokens))}]`;
  return range.text.length > 0 ? `${range.text}\u0000${mediaDigest}` : mediaDigest;
}
