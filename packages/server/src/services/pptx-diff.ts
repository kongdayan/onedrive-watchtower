import { createHash } from 'node:crypto';
import type JSZip from 'jszip';
import type { DocStructuralChange } from '@watchtower/shared';

export interface PptxLabelInfo {
  id: string;
  enabled: boolean;
  removed: boolean;
  method: string;
}

export interface PptxSlideStructure {
  slideNum: number;
  partName: string;
  layoutSig: string;
  shapeCount: number;
  picCount: number;
  hasNotes: boolean;
  hasSmartArt: boolean;
  hasCharts: boolean;
  hasComments: boolean;
}

export interface PptxStructureSnapshot {
  slideCount: number;
  slides: PptxSlideStructure[];
  media: Record<string, { size: number; hash: string }>;
  labelInfo: PptxLabelInfo | null;
  notesCount: number;
  commentsCount: number;
  smartArtCount: number;
  chartsCount: number;
}

function decodeXml(value: string): string {
  const entities: Record<string, string> = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" };
  return value.replace(
    /&(amp|lt|gt|quot|apos|#x[\da-fA-F]+|#\d+);/g,
    (raw: string, key: string) => {
      if (!key.startsWith('#')) return entities[key] ?? raw;
      const n = key.startsWith('#x') ? parseInt(key.slice(2), 16) : Number(key.slice(1));
      return n <= 0x10ffff ? String.fromCodePoint(n) : raw;
    },
  );
}

/**
 * Extracts readable paragraphs from DrawingML XML (`<a:p>`).
 * Joins `<a:t>` runs inside each paragraph so words styled differently stay on one line,
 * while falling back cleanly to bare `<a:t>` elements if no `<a:p>` wrapper is present.
 */
export function extractDrawingParagraphs(xml: string, stripSlideNumField = false): string[] {
  const source = stripSlideNumField
    ? xml
        .replace(/<a:fld\b[^>]*\btype="slidenum"[^>]*>[\s\S]*?<\/a:fld>/gi, '')
        .replace(/<p:sp\b[^>]*>(?:(?!<\/p:sp>)[\s\S])*?<p:ph\b[^>]*\btype="sldNum"[^>]*\/?>[\s\S]*?<\/p:sp>/gi, '')
    : xml;

  const paragraphs: string[] = [];
  const pRe = /<a:p\b[^>]*>([\s\S]*?)<\/a:p>/g;
  let hasParagraphTag = false;

  for (const m of source.matchAll(pRe)) {
    hasParagraphTag = true;
    const inner = (m[1] ?? '')
      .replace(/<a:tab\b[^>]*\/>/g, '<a:t>\t</a:t>')
      .replace(/<a:br\b[^>]*\/>/g, '<a:t>\n</a:t>');
    const joined = Array.from(inner.matchAll(/<a:t\b[^>]*>([^<]*)<\/a:t>/g), (t) =>
      decodeXml(t[1] ?? ''),
    ).join('');
    for (const line of joined.split('\n')) {
      const cleaned = line.replace(/[ \t]+$/g, '');
      if (cleaned.trim()) paragraphs.push(cleaned);
    }
  }

  if (!hasParagraphTag) {
    for (const t of source.matchAll(/<a:t\b[^>]*>([^<]*)<\/a:t>/g)) {
      const cleaned = decodeXml(t[1] ?? '');
      if (cleaned.trim()) paragraphs.push(cleaned);
    }
  }

  return paragraphs;
}

function extractChartLines(xml: string): string[] {
  const lines: string[] = [];
  const titleBlock = /<c:title\b[^>]*>([\s\S]*?)<\/c:title>/.exec(xml)?.[1];
  if (titleBlock) {
    const titleText = extractDrawingParagraphs(titleBlock).join(' ').trim();
    if (titleText) lines.push(`标题：${titleText}`);
  }
  const seriesRe = /<c:ser\b[^>]*>([\s\S]*?)<\/c:ser>/g;
  let serIndex = 0;
  for (const sm of xml.matchAll(seriesRe)) {
    serIndex += 1;
    const serXml = sm[1] ?? '';
    const txBlock = /<c:tx\b[^>]*>([\s\S]*?)<\/c:tx>/.exec(serXml)?.[1] ?? '';
    const serName =
      Array.from(txBlock.matchAll(/<c:v\b[^>]*>([^<]*)<\/c:v>/g), (m) => decodeXml(m[1] ?? ''))
        .join(' ')
        .trim() || `系列 ${serIndex}`;
    const catBlock = /<c:cat\b[^>]*>([\s\S]*?)<\/c:cat>/.exec(serXml)?.[1] ?? '';
    const cats = Array.from(catBlock.matchAll(/<c:v\b[^>]*>([^<]*)<\/c:v>/g), (m) =>
      decodeXml(m[1] ?? '').trim(),
    );
    const valBlock = /<c:val\b[^>]*>([\s\S]*?)<\/c:val>/.exec(serXml)?.[1] ?? '';
    const vals = Array.from(valBlock.matchAll(/<c:v\b[^>]*>([^<]*)<\/c:v>/g), (m) =>
      decodeXml(m[1] ?? '').trim(),
    );
    if (vals.length) {
      const pairs = vals
        .slice(0, 12)
        .map((v, i) => (cats[i] ? `${cats[i]}=${v}` : v))
        .join(', ');
      lines.push(`${serName}：${pairs}${vals.length > 12 ? '…' : ''}`);
    } else if (serName && serName !== `系列 ${serIndex}`) {
      lines.push(serName);
    }
  }
  if (!lines.length) {
    const fallback = extractDrawingParagraphs(xml);
    if (fallback.length) lines.push(fallback.join(' '));
  }
  return lines;
}

function extractCommentLines(xml: string, authorMap: Map<string, string>): string[] {
  const lines: string[] = [];
  // Classic PowerPoint comments: <p:cm authorId="..."><p:text>...</p:text></p:cm>
  for (const m of xml.matchAll(/<p:cm\b([^>]*)>([\s\S]*?)<\/p:cm>/g)) {
    const attrs = m[1] ?? '';
    const body = m[2] ?? '';
    const authorId = /\bauthorId="([^"]+)"/.exec(attrs)?.[1] ?? '';
    const author = authorMap.get(authorId) ?? '';
    const text = decodeXml(/<p:text\b[^>]*>([\s\S]*?)<\/p:text>/.exec(body)?.[1] ?? '').trim();
    if (text) lines.push(author ? `${author}：${text}` : text);
  }
  // Modern Office 365 comments: <p188:cm ...><p188:txBody>...<a:t>...</p188:txBody></p188:cm>
  for (const m of xml.matchAll(/<[\w-]+:cm\b([^>]*)>([\s\S]*?)<\/[\w-]+:cm>/g)) {
    const attrs = m[1] ?? '';
    const body = m[2] ?? '';
    if (/<p:text\b/.test(body)) continue;
    const authorId = /\bauthorId="([^"]+)"/.exec(attrs)?.[1] ?? '';
    const author = authorMap.get(authorId) ?? '';
    const paras = extractDrawingParagraphs(body).join(' ').trim();
    if (paras) lines.push(author ? `${author}：${paras}` : paras);
  }
  return lines;
}

function resolveRelativePart(basePart: string, target: string): string {
  if (!target || target.startsWith('http://') || target.startsWith('https://')) return '';
  if (target.startsWith('/')) return target.slice(1);
  const dirParts = basePart.split('/').slice(0, -1);
  for (const seg of target.split('/')) {
    if (!seg || seg === '.') continue;
    if (seg === '..') dirParts.pop();
    else dirParts.push(seg);
  }
  return dirParts.join('/');
}

function parseRelsMap(relsXml: string, ownerPart: string): Map<string, { type: string; target: string }> {
  const map = new Map<string, { type: string; target: string }>();
  for (const m of relsXml.matchAll(/<Relationship\b([^>]+)\/?>/g)) {
    const attrs = m[1] ?? '';
    const id = /\bId="([^"]+)"/.exec(attrs)?.[1];
    const type = /\bType="([^"]+)"/.exec(attrs)?.[1] ?? '';
    const rawTarget = /\bTarget="([^"]+)"/.exec(attrs)?.[1] ?? '';
    const mode = /\bTargetMode="([^"]+)"/.exec(attrs)?.[1] ?? '';
    if (!id || !rawTarget || mode.toLowerCase() === 'external') continue;
    const target = resolveRelativePart(ownerPart, rawTarget);
    if (target) map.set(id, { type: type.toLowerCase(), target });
  }
  return map;
}

/**
 * Computes a namespace-order-insensitive visual/layout signature for a slide XML.
 * Captures shape counts, picture counts, image references, geometry (`off`/`ext`),
 * rotations, and explicit colors while ignoring harmless Mac/Windows `xmlns` reordering.
 */
function computeSlideLayoutSignature(
  slideXml: string,
  rels: Map<string, { type: string; target: string }>,
): { layoutSig: string; shapeCount: number; picCount: number } {
  const shapeCount = (slideXml.match(/<p:(?:sp|cxnSp|grpSp|graphicFrame)\b/g) ?? []).length;
  const picCount = (slideXml.match(/<p:pic\b/g) ?? []).length;
  const tokens: string[] = [`sp:${shapeCount}`, `pic:${picCount}`];

  for (const m of slideXml.matchAll(/<a:off\b([^>]*)\/>/g)) {
    const a = m[1] ?? '';
    const x = /\bx="([^"]+)"/.exec(a)?.[1] ?? '';
    const y = /\by="([^"]+)"/.exec(a)?.[1] ?? '';
    tokens.push(`off:${x},${y}`);
  }
  for (const m of slideXml.matchAll(/<a:ext\b([^>]*)\/>/g)) {
    const a = m[1] ?? '';
    const cx = /\bcx="([^"]+)"/.exec(a)?.[1] ?? '';
    const cy = /\bcy="([^"]+)"/.exec(a)?.[1] ?? '';
    tokens.push(`ext:${cx},${cy}`);
  }
  for (const m of slideXml.matchAll(/<a:xfrm\b([^>]*)>/g)) {
    const rot = /\brot="([^"]+)"/.exec(m[1] ?? '')?.[1];
    if (rot) tokens.push(`rot:${rot}`);
  }
  for (const m of slideXml.matchAll(/<a:blip\b([^>]*)\/?>/g)) {
    const embed = /\br:embed="([^"]+)"/.exec(m[1] ?? '')?.[1];
    const target = embed ? rels.get(embed)?.target : undefined;
    if (target) tokens.push(`img:${target}`);
  }
  for (const m of slideXml.matchAll(/<a:srgbClr\b[^>]*\bval="([^"]+)"/g)) {
    tokens.push(`rgb:${m[1]}`);
  }
  for (const m of slideXml.matchAll(/<a:prstGeom\b[^>]*\bprst="([^"]+)"/g)) {
    tokens.push(`geom:${m[1]}`);
  }
  const layoutSig = createHash('sha1').update(tokens.join('|')).digest('hex').slice(0, 16);
  return { layoutSig, shapeCount, picCount };
}

function parseLabelInfo(xml: string): PptxLabelInfo | null {
  const m = /<[\w-]+:label\b([^>]+)\/?>/i.exec(xml);
  if (!m) return null;
  const attrs = m[1] ?? '';
  const id = /\bid="([^"]*)"/i.exec(attrs)?.[1] ?? '';
  const enabled = /\benabled="(1|true)"/i.test(attrs);
  const removed = /\bremoved="(1|true)"/i.test(attrs);
  const method = /\bmethod="([^"]*)"/i.exec(attrs)?.[1] ?? '';
  return { id, enabled, removed, method };
}

function formatDeltaBytes(delta: number): string {
  const abs = Math.abs(delta);
  const sign = delta >= 0 ? '+' : '-';
  if (abs >= 1024 * 1024) return `${sign}${(abs / (1024 * 1024)).toFixed(1)} MB`;
  if (abs >= 1024) return `${sign}${Math.round(abs / 1024)} KB`;
  return `${sign}${abs} B`;
}

export async function extractPptxDeep(
  zip: JSZip,
  xmlFn: (name: string) => Promise<string>,
  textLimit: number,
): Promise<{ text: string; structure: PptxStructureSnapshot }> {
  // 1. Parse comment authors if available
  const authorMap = new Map<string, string>();
  for (const authorPart of ['ppt/commentAuthors.xml', 'ppt/authors.xml']) {
    if (zip.file(authorPart)) {
      try {
        const axml = await xmlFn(authorPart);
        for (const m of axml.matchAll(/<[\w-]+:cmAuthor\b([^>]+)\/?>|<[\w-]+:author\b([^>]+)\/?>/g)) {
          const attrs = m[1] ?? m[2] ?? '';
          const id = /\bid="([^"]+)"/.exec(attrs)?.[1];
          const name = /\bname="([^"]+)"/.exec(attrs)?.[1];
          if (id && name) authorMap.set(id, decodeXml(name));
        }
      } catch {
        /* Ignore malformed comment author files. */
      }
    }
  }

  // 2. Determine slide order (prefer presentation.xml sldIdLst, fallback to numeric slideN.xml order)
  const slidePattern = /^ppt\/slides\/slide(\d+)\.xml$/;
  const allSlideFiles = zip
    .file(slidePattern)
    .map((f) => f.name)
    .sort((a, b) => a.localeCompare(b, 'en', { numeric: true }));

  let orderedSlideParts: string[] = [];
  if (zip.file('ppt/presentation.xml') && zip.file('ppt/_rels/presentation.xml.rels')) {
    try {
      const [presXml, presRelsXml] = await Promise.all([
        xmlFn('ppt/presentation.xml'),
        xmlFn('ppt/_rels/presentation.xml.rels'),
      ]);
      const presRels = parseRelsMap(presRelsXml, 'ppt/presentation.xml');
      const seen = new Set<string>();
      for (const m of presXml.matchAll(/<p:sldId\b[^>]*\br:id="([^"]+)"/g)) {
        const target = m[1] ? presRels.get(m[1])?.target : undefined;
        if (target && zip.file(target) && !seen.has(target)) {
          seen.add(target);
          orderedSlideParts.push(target);
        }
      }
      for (const f of allSlideFiles) {
        if (!seen.has(f)) orderedSlideParts.push(f);
      }
    } catch {
      orderedSlideParts = allSlideFiles;
    }
  } else {
    orderedSlideParts = allSlideFiles;
  }

  const visitedExtras = new Set<string>();
  const slidesStruct: PptxSlideStructure[] = [];
  let notesCount = 0;
  let commentsCount = 0;
  let smartArtCount = 0;
  let chartsCount = 0;
  let text = '';

  for (let i = 0; i < orderedSlideParts.length; i += 1) {
    const partName = orderedSlideParts[i]!;
    const fileNum = Number(slidePattern.exec(partName)?.[1] ?? i + 1);
    const displayNum =
      zip.file('ppt/presentation.xml') && zip.file('ppt/_rels/presentation.xml.rels')
        ? i + 1
        : fileNum;

    const slideXml = await xmlFn(partName);
    const relsPath = partName.replace(/^ppt\/slides\/([^/]+)$/, 'ppt/slides/_rels/$1.rels');
    let rels = new Map<string, { type: string; target: string }>();
    if (zip.file(relsPath)) {
      try {
        rels = parseRelsMap(await xmlFn(relsPath), partName);
      } catch {
        rels = new Map();
      }
    }

    const slideParas = extractDrawingParagraphs(slideXml);
    const { layoutSig, shapeCount, picCount } = computeSlideLayoutSignature(slideXml, rels);

    const smartArtLines: string[] = [];
    const chartLines: string[] = [];
    const notesLines: string[] = [];
    const commentLines: string[] = [];

    for (const rel of rels.values()) {
      if (!zip.file(rel.target)) continue;
      if (rel.type.includes('diagramdata') || /^ppt\/diagrams\/data\d+\.xml$/i.test(rel.target)) {
        visitedExtras.add(rel.target);
        try {
          const lines = extractDrawingParagraphs(await xmlFn(rel.target));
          if (lines.length) {
            smartArtCount += 1;
            smartArtLines.push(...lines);
          }
        } catch {
          /* Ignore unreadable SmartArt XML. */
        }
      } else if (rel.type.includes('/chart') || /^ppt\/charts\/chart\d+\.xml$/i.test(rel.target)) {
        visitedExtras.add(rel.target);
        try {
          const lines = extractChartLines(await xmlFn(rel.target));
          if (lines.length) {
            chartsCount += 1;
            chartLines.push(...lines);
          }
        } catch {
          /* Ignore unreadable chart XML. */
        }
      } else if (
        rel.type.includes('notesslide') ||
        /^ppt\/notesSlides\/notesSlide\d+\.xml$/i.test(rel.target)
      ) {
        visitedExtras.add(rel.target);
        try {
          const lines = extractDrawingParagraphs(await xmlFn(rel.target), true);
          if (lines.length) {
            notesCount += 1;
            notesLines.push(...lines);
          }
        } catch {
          /* Ignore unreadable notesSlide XML. */
        }
      } else if (rel.type.includes('comment') || /^ppt\/comments\//i.test(rel.target)) {
        visitedExtras.add(rel.target);
        try {
          const lines = extractCommentLines(await xmlFn(rel.target), authorMap);
          if (lines.length) {
            commentsCount += lines.length;
            commentLines.push(...lines);
          }
        } catch {
          /* Ignore unreadable comment XML. */
        }
      }
    }

    slidesStruct.push({
      slideNum: displayNum,
      partName,
      layoutSig,
      shapeCount,
      picCount,
      hasNotes: notesLines.length > 0,
      hasSmartArt: smartArtLines.length > 0,
      hasCharts: chartLines.length > 0,
      hasComments: commentLines.length > 0,
    });

    if (text.length < textLimit) {
      const blocks: string[] = [];
      if (slideParas.length) blocks.push(slideParas.join('\n'));
      if (smartArtLines.length) blocks.push(`[SmartArt] ${smartArtLines.join(' / ')}`);
      if (chartLines.length) blocks.push(`[嵌入图表] ${chartLines.join('；')}`);
      if (notesLines.length) blocks.push(`[演讲者备注] ${notesLines.join(' ')}`);
      if (commentLines.length) blocks.push(`[批注] ${commentLines.join('；')}`);
      text += `--- Slide ${displayNum} ---\n${blocks.join('\n')}\n`;
    }
  }

  // 3. Pick up any unlinked SmartArt / notes / comments / charts (e.g., simplified test zips without .rels)
  const extraParts: Array<{
    pattern: RegExp;
    label: string;
    parse: (xml: string) => string[];
    onHit: (n: number) => void;
  }> = [
    {
      pattern: /^ppt\/diagrams\/data(\d+)\.xml$/i,
      label: 'SmartArt',
      parse: (x) => extractDrawingParagraphs(x),
      onHit: () => {
        smartArtCount += 1;
      },
    },
    {
      pattern: /^ppt\/charts\/chart(\d+)\.xml$/i,
      label: '嵌入图表',
      parse: (x) => extractChartLines(x),
      onHit: () => {
        chartsCount += 1;
      },
    },
    {
      pattern: /^ppt\/notesSlides\/notesSlide(\d+)\.xml$/i,
      label: '演讲者备注',
      parse: (x) => extractDrawingParagraphs(x, true),
      onHit: () => {
        notesCount += 1;
      },
    },
    {
      pattern: /^ppt\/comments\/(?:modern)?comment\d*\.xml$/i,
      label: '批注',
      parse: (x) => extractCommentLines(x, authorMap),
      onHit: (n) => {
        commentsCount += n;
      },
    },
  ];
  for (const spec of extraParts) {
    const files = zip
      .file(spec.pattern)
      .filter((f) => !visitedExtras.has(f.name))
      .sort((a, b) => a.name.localeCompare(b.name, 'en', { numeric: true }));
    for (const f of files) {
      try {
        const lines = spec.parse(await xmlFn(f.name));
        if (!lines.length) continue;
        spec.onHit(lines.length);
        if (text.length < textLimit) {
          text += `[${spec.label}] ${lines.join(' / ')}\n`;
        }
      } catch {
        /* Ignore unreadable extra part. */
      }
    }
  }

  // 4. Hash embedded media files (`ppt/media/*`) for image/video addition, removal, or replacement detection
  const media: Record<string, { size: number; hash: string }> = {};
  const mediaFiles = zip.file(/^ppt\/media\/.+$/);
  for (const mf of mediaFiles) {
    try {
      const buf = await mf.async('nodebuffer');
      media[mf.name] = {
        size: buf.length,
        hash: createHash('sha1').update(buf).digest('hex').slice(0, 16),
      };
    } catch {
      /* Ignore unreadable media asset. */
    }
  }

  // 5. Parse Purview sensitivity label (`docMetadata/LabelInfo.xml`)
  let labelInfo: PptxLabelInfo | null = null;
  if (zip.file('docMetadata/LabelInfo.xml')) {
    try {
      labelInfo = parseLabelInfo(await xmlFn('docMetadata/LabelInfo.xml'));
    } catch {
      labelInfo = null;
    }
  }

  return {
    text: text.trimEnd(),
    structure: {
      slideCount: slidesStruct.length,
      slides: slidesStruct,
      media,
      labelInfo,
      notesCount,
      commentsCount,
      smartArtCount,
      chartsCount,
    },
  };
}

export function diffPptxStructures(
  oldStruct: PptxStructureSnapshot,
  newStruct: PptxStructureSnapshot,
  options: { addedLines: number; removedLines: number; buffersEqual?: boolean },
): DocStructuralChange[] {
  const changes: DocStructuralChange[] = [];

  // 1. Slide count delta
  if (oldStruct.slideCount !== newStruct.slideCount) {
    const delta = newStruct.slideCount - oldStruct.slideCount;
    changes.push({
      category: 'slides',
      label: '幻灯片页数变化',
      detail: `${oldStruct.slideCount} 页 → ${newStruct.slideCount} 页（${delta > 0 ? `+${delta}` : delta} 页）`,
    });
  }

  // 2. Media / image diff (comparing by content hash to avoid rename false positives)
  const oldEntries = Object.entries(oldStruct.media);
  const newEntries = Object.entries(newStruct.media);
  const oldHashCounts = new Map<string, number>();
  for (const [, info] of oldEntries) {
    oldHashCounts.set(info.hash, (oldHashCounts.get(info.hash) ?? 0) + 1);
  }
  const newHashCounts = new Map<string, number>();
  for (const [, info] of newEntries) {
    newHashCounts.set(info.hash, (newHashCounts.get(info.hash) ?? 0) + 1);
  }
  let mediaAdded = 0;
  let mediaRemoved = 0;
  let mediaReplaced = 0;
  const matchedOld = new Set<string>();
  const matchedNew = new Set<string>();

  for (const [name, newInfo] of newEntries) {
    const oldInfo = oldStruct.media[name];
    if (oldInfo && oldInfo.hash !== newInfo.hash && !oldHashCounts.has(newInfo.hash)) {
      mediaReplaced += 1;
      matchedOld.add(name);
      matchedNew.add(name);
    }
  }
  for (const [name, info] of newEntries) {
    if (matchedNew.has(name)) continue;
    const prevCount = oldHashCounts.get(info.hash) ?? 0;
    if (prevCount > 0) oldHashCounts.set(info.hash, prevCount - 1);
    else mediaAdded += 1;
  }
  for (const [name, info] of oldEntries) {
    if (matchedOld.has(name)) continue;
    const nextCount = newHashCounts.get(info.hash) ?? 0;
    if (nextCount > 0) newHashCounts.set(info.hash, nextCount - 1);
    else mediaRemoved += 1;
  }

  if (mediaAdded || mediaRemoved || mediaReplaced) {
    const oldBytes = oldEntries.reduce((s, [, m]) => s + m.size, 0);
    const newBytes = newEntries.reduce((s, [, m]) => s + m.size, 0);
    const parts: string[] = [];
    if (mediaAdded) parts.push(`新增 ${mediaAdded} 个`);
    if (mediaRemoved) parts.push(`删除 ${mediaRemoved} 个`);
    if (mediaReplaced) parts.push(`替换 ${mediaReplaced} 个`);
    const sizeDelta = newBytes - oldBytes;
    changes.push({
      category: 'media',
      label: '图片 / 媒体变更',
      detail: `${parts.join('、')}${sizeDelta !== 0 ? `（体积 ${formatDeltaBytes(sizeDelta)}）` : ''}`,
    });
  }

  // 3. Visual layout / shape geometry changes (immune to Mac/Windows xmlns attribute reordering)
  const layoutChangedSlides: number[] = [];
  const compareLen = Math.min(oldStruct.slides.length, newStruct.slides.length);
  for (let i = 0; i < compareLen; i += 1) {
    const prev = oldStruct.slides[i]!;
    const curr = newStruct.slides[i]!;
    if (
      prev.layoutSig !== curr.layoutSig ||
      prev.shapeCount !== curr.shapeCount ||
      prev.picCount !== curr.picCount
    ) {
      layoutChangedSlides.push(curr.slideNum);
    }
  }
  if (layoutChangedSlides.length) {
    const preview = layoutChangedSlides.slice(0, 8).join('、');
    const suffix = layoutChangedSlides.length > 8 ? ` 等共 ${layoutChangedSlides.length} 页` : ' 页';
    changes.push({
      category: 'layout',
      label: '版式 / 图形调整',
      detail: `第 ${preview}${suffix}存在图形数量、位置、尺寸或配色变动`,
    });
  }

  // 4. Sensitivity / Purview label change
  const ol = oldStruct.labelInfo;
  const nl = newStruct.labelInfo;
  if (JSON.stringify(ol) !== JSON.stringify(nl)) {
    let detail = '文件敏感度密级标签已更新';
    if ((!ol || !ol.enabled || ol.removed) && nl?.enabled && !nl.removed) {
      detail = `已启用公司敏感度密级标签${nl.method ? `（${nl.method}）` : ''}`;
    } else if (ol?.enabled && !ol.removed && (!nl || !nl.enabled || nl.removed)) {
      detail = '已移除或关闭敏感度密级标签';
    } else if (ol?.method !== nl?.method && nl?.method) {
      detail = `密级标签方式变更为 ${nl.method}`;
    }
    changes.push({
      category: 'label',
      label: '密级标签变更',
      detail,
    });
  }

  // 5. Notes / comments structural deltas
  if (oldStruct.notesCount !== newStruct.notesCount) {
    const delta = newStruct.notesCount - oldStruct.notesCount;
    changes.push({
      category: 'notes',
      label: '演讲者备注变更',
      detail: `含备注页数 ${oldStruct.notesCount} → ${newStruct.notesCount}（${delta > 0 ? `+${delta}` : delta}）`,
    });
  }
  if (oldStruct.commentsCount !== newStruct.commentsCount) {
    const delta = newStruct.commentsCount - oldStruct.commentsCount;
    changes.push({
      category: 'comments',
      label: '幻灯片批注变更',
      detail: `批注数 ${oldStruct.commentsCount} → ${newStruct.commentsCount}（${delta > 0 ? `+${delta}` : delta}）`,
    });
  }

  // 6. Pure metadata/resave fallback when text & structural checks both found zero substantive changes
  if (
    changes.length === 0 &&
    options.addedLines === 0 &&
    options.removedLines === 0 &&
    options.buffersEqual === false
  ) {
    changes.push({
      category: 'metadata',
      label: '仅元信息或重新保存',
      detail: '正文、图片、图形与密级标签均无实质变动（可能仅更新了属性、母版日期或客户端格式）',
    });
  }

  return changes;
}
