import type { EnsureParagraphStyleSpec } from '@docx-editor.dev/core/contracts/document';
import type { Editor } from '@docx-editor.dev/core/contracts/editor';
import type { ToggleListPreset } from '@docx-editor.dev/core/contracts/types';
import type { ParagraphBorderEdgeWrite } from '@docx-editor.dev/core/store';

export type DocumentStyleEntry = ReturnType<Editor['getDocumentStyles']>[number];

export interface OfficialHeadingPresetItem {
  readonly id: 'normal' | 'heading1' | 'heading2' | 'heading3' | 'heading4';
  readonly defaultStyleId: string;
  readonly builtInName: string;
  readonly label: string;
  readonly badge: string;
  readonly sub: string;
  readonly shortcutDigit: '0' | '1' | '2' | '3' | '4';
  readonly testId: string;
  readonly previewClass: string;
  readonly spec: EnsureParagraphStyleSpec;
}

/**
 * GB/T 9704-2012 党政机关公文标准正文与一～四级标题预设：
 * - 若文档已定义对应内置样式（Normal / heading 1~4），自动复用其 styleId；
 * - 若文档缺失（常见于 WPS 导出原稿），写入符合 GB/T 9704 与 OOXML `w:outlineLvl` 的标准样式定义，
 *   同步生效于正文排版、左下角「大纲导航」、自动目录（TOC）以及导出到 Word/WPS。
 */
export const OFFICIAL_HEADING_PRESETS: readonly OfficialHeadingPresetItem[] = [
  {
    id: 'normal',
    defaultStyleId: 'Normal',
    builtInName: 'normal',
    label: '正文',
    badge: '正文',
    sub: '仿宋 三号',
    shortcutDigit: '0',
    testId: 'heading-style-normal',
    previewClass: 'is-normal',
    spec: {
      name: 'Normal',
      fontFamily: '仿宋_GB2312',
      asciiFontFamily: 'Times New Roman',
      fontSizePt: 16,
      bold: false,
      italic: false,
      color: '000000',
      alignment: 'justify',
      spaceBeforePt: 0,
      spaceAfterPt: 0,
      lineSpacing: { rule: 'exact', value: 28 },
    },
  },
  {
    id: 'heading1',
    defaultStyleId: 'Heading1',
    builtInName: 'heading 1',
    label: '一级标题',
    badge: 'H1',
    sub: '黑体 三号',
    shortcutDigit: '1',
    testId: 'heading-style-h1',
    previewClass: 'is-h1',
    spec: {
      name: 'heading 1',
      outlineLevel: 0,
      fontFamily: '黑体',
      asciiFontFamily: 'Times New Roman',
      fontSizePt: 16,
      bold: true,
      italic: false,
      color: '000000',
      alignment: 'left',
      spaceBeforePt: 9,
      spaceAfterPt: 1.5,
      lineSpacing: { rule: 'exact', value: 28 },
      indentFirstLineTwips: 640,
      indentFirstLineChars: 200,
      keepNext: true,
      keepLines: true,
    },
  },
  {
    id: 'heading2',
    defaultStyleId: 'Heading2',
    builtInName: 'heading 2',
    label: '二级标题',
    badge: 'H2',
    sub: '楷体 三号',
    shortcutDigit: '2',
    testId: 'heading-style-h2',
    previewClass: 'is-h2',
    spec: {
      name: 'heading 2',
      outlineLevel: 1,
      fontFamily: '楷体_GB2312',
      asciiFontFamily: 'Times New Roman',
      fontSizePt: 16,
      bold: true,
      italic: false,
      color: '000000',
      alignment: 'left',
      spaceBeforePt: 3.5,
      spaceAfterPt: 0,
      lineSpacing: { rule: 'exact', value: 28 },
      indentFirstLineTwips: 640,
      indentFirstLineChars: 200,
      keepNext: true,
      keepLines: true,
    },
  },
  {
    id: 'heading3',
    defaultStyleId: 'Heading3',
    builtInName: 'heading 3',
    label: '三级标题',
    badge: 'H3',
    sub: '仿宋加粗 三号',
    shortcutDigit: '3',
    testId: 'heading-style-h3',
    previewClass: 'is-h3',
    spec: {
      name: 'heading 3',
      outlineLevel: 2,
      fontFamily: '仿宋_GB2312',
      asciiFontFamily: 'Times New Roman',
      fontSizePt: 16,
      bold: true,
      italic: false,
      color: '000000',
      alignment: 'left',
      spaceBeforePt: 2,
      spaceAfterPt: 0,
      lineSpacing: { rule: 'exact', value: 28 },
      indentFirstLineTwips: 640,
      indentFirstLineChars: 200,
      keepNext: true,
      keepLines: true,
    },
  },
  {
    id: 'heading4',
    defaultStyleId: 'Heading4',
    builtInName: 'heading 4',
    label: '四级标题',
    badge: 'H4',
    sub: '仿宋 三号',
    shortcutDigit: '4',
    testId: 'heading-style-h4',
    previewClass: 'is-h4',
    spec: {
      name: 'heading 4',
      outlineLevel: 3,
      fontFamily: '仿宋_GB2312',
      asciiFontFamily: 'Times New Roman',
      fontSizePt: 16,
      bold: false,
      italic: false,
      color: '000000',
      alignment: 'left',
      spaceBeforePt: 0,
      spaceAfterPt: 0,
      lineSpacing: { rule: 'exact', value: 28 },
      indentFirstLineTwips: 640,
      indentFirstLineChars: 200,
      keepNext: true,
      keepLines: true,
    },
  },
];

export interface ResolvedHeadingTarget {
  readonly styleId: string;
  readonly exists: boolean;
  readonly entry: DocumentStyleEntry | null;
}

/** Resolve the concrete `styleId` to apply for one official heading/body preset in this document. */
export function resolveHeadingTargetStyle(
  preset: OfficialHeadingPresetItem,
  styles: readonly DocumentStyleEntry[]
): ResolvedHeadingTarget {
  const paragraphStyles = styles.filter((s) => s.type === 'paragraph');
  const byName = paragraphStyles.find(
    (s) => s.name.trim().toLowerCase() === preset.builtInName
  );
  if (byName) return { styleId: byName.styleId, exists: true, entry: byName };
  const byId = paragraphStyles.find(
    (s) => s.styleId.toLowerCase() === preset.defaultStyleId.toLowerCase()
  );
  if (byId) return { styleId: byId.styleId, exists: true, entry: byId };
  return { styleId: preset.defaultStyleId, exists: false, entry: null };
}

const HEADING_LEVEL_CN = ['', '一', '二', '三', '四', '五', '六', '七', '八', '九'] as const;

const BUILT_IN_EXTRA_LABELS: Readonly<Record<string, string>> = {
  title: '文档标题',
  subtitle: '副标题',
  quote: '引用',
  'intense quote': '明显引用',
  'no spacing': '无间隔',
  'list paragraph': '列表段落',
};

const INTERNAL_NOISE_STYLE_RE =
  /^(footer|header|balloon text|document map|normal \(web\)|body text.*|bodytext|table of authorities.*|char char.*|_style\s*\d*|default|p\d+|toc\s*\d*|footnote text|endnote text|comment text|caption)$/i;

export interface HeadingTriggerDisplay {
  readonly label: string;
  readonly isHeading: boolean;
  readonly activePresetId: OfficialHeadingPresetItem['id'] | null;
  readonly activeStyleId: string | null;
}

/** Resolve the label and active highlight for the quick-bar heading/style trigger button. */
export function resolveCurrentHeadingTrigger(
  currentStyleId: string | null | undefined,
  styles: readonly DocumentStyleEntry[]
): HeadingTriggerDisplay {
  if (!currentStyleId) {
    return { label: '正文', isHeading: false, activePresetId: 'normal', activeStyleId: null };
  }
  const match = styles.find((s) => s.type === 'paragraph' && s.styleId === currentStyleId);
  const lowerName = (match?.name ?? currentStyleId).trim().toLowerCase();
  const lowerId = currentStyleId.trim().toLowerCase();

  if (lowerName === 'normal' || lowerId === 'normal') {
    return {
      label: '正文',
      isHeading: false,
      activePresetId: 'normal',
      activeStyleId: currentStyleId,
    };
  }
  const headingMatch = /^heading\s*([1-9])$/.exec(lowerName) ?? /^heading([1-9])$/.exec(lowerId);
  if (headingMatch) {
    const level = Number(headingMatch[1]);
    const presetId =
      level >= 1 && level <= 4
        ? (`heading${level}` as OfficialHeadingPresetItem['id'])
        : null;
    const cn = HEADING_LEVEL_CN[level] ?? String(level);
    return {
      label: `${cn}级标题`,
      isHeading: true,
      activePresetId: presetId,
      activeStyleId: currentStyleId,
    };
  }
  const friendly = BUILT_IN_EXTRA_LABELS[lowerName] ?? match?.name ?? currentStyleId;
  return {
    label: friendly.length > 7 ? `${friendly.slice(0, 6)}…` : friendly,
    isHeading: false,
    activePresetId: null,
    activeStyleId: currentStyleId,
  };
}

export interface ExtraParagraphStyleOption {
  readonly styleId: string;
  readonly label: string;
}

/** Collect clean extra paragraph styles defined in the document outside Normal and Heading 1-4. */
export function collectExtraParagraphStyles(
  styles: readonly DocumentStyleEntry[]
): readonly ExtraParagraphStyleOption[] {
  const coreStyleIds = new Set(
    OFFICIAL_HEADING_PRESETS.map((preset) => resolveHeadingTargetStyle(preset, styles))
      .filter((resolved) => resolved.exists)
      .map((resolved) => resolved.styleId)
  );
  const extras: ExtraParagraphStyleOption[] = [];
  for (const style of styles) {
    if (style.type !== 'paragraph') continue;
    if (coreStyleIds.has(style.styleId)) continue;
    const rawName = style.name.trim();
    const lower = rawName.toLowerCase();
    if (!rawName || INTERNAL_NOISE_STYLE_RE.test(rawName)) continue;
    const headingMatch = /^heading\s*([5-9])$/.exec(lower);
    const label = headingMatch
      ? `${HEADING_LEVEL_CN[Number(headingMatch[1])] ?? headingMatch[1]}级标题`
      : (BUILT_IN_EXTRA_LABELS[lower] ?? rawName);
    extras.push({ styleId: style.styleId, label });
  }
  return extras;
}

export interface CnNumberingPresetItem {
  readonly preset: ToggleListPreset;
  readonly label: string;
  readonly sub: string;
  readonly testId: string;
}

export const CN_NUMBERING_PRESETS: readonly CnNumberingPresetItem[] = [
  {
    preset: 'cn-heading1',
    label: '一、 二、 三、',
    sub: '一级公文标题',
    testId: 'num-cn-heading1',
  },
  {
    preset: 'cn-heading2',
    label: '（一） （二） （三）',
    sub: '二级公文标题',
    testId: 'num-cn-heading2',
  },
  { preset: 'cn-decimal', label: '1. 2. 3.', sub: '三级阿拉伯数字', testId: 'num-cn-decimal' },
  { preset: 'cn-paren', label: '（1） （2） （3）', sub: '四级括号数字', testId: 'num-cn-paren' },
];

export interface ParagraphBorderPresetItem {
  readonly id: string;
  readonly label: string;
  readonly testId: string;
  readonly previewClass: string;
  readonly mode: 'merge' | 'replace';
  readonly edges: readonly ParagraphBorderEdgeWrite[];
}

const THIN_EDGE = { val: 'single', sz: '6', space: '4', color: '334155' } as const;
const BOX_EDGE = { val: 'single', sz: '6', space: '4', color: '64748B' } as const;

export const PARAGRAPH_BORDER_PRESETS: readonly ParagraphBorderPresetItem[] = [
  {
    id: 'bottom-thin',
    label: '下框线',
    testId: 'border-bottom-thin',
    previewClass: 'is-bottom-thin',
    mode: 'merge',
    edges: [{ edge: 'bottom', attributes: THIN_EDGE }],
  },
  {
    id: 'official-red',
    label: '公文红线（2.25磅）',
    testId: 'border-official-red',
    previewClass: 'is-official-red',
    mode: 'merge',
    edges: [
      { edge: 'bottom', attributes: { val: 'single', sz: '18', space: '4', color: 'DC2626' } },
    ],
  },
  {
    id: 'official-double-red',
    label: '公文双红线',
    testId: 'border-official-double-red',
    previewClass: 'is-official-double-red',
    mode: 'merge',
    edges: [
      { edge: 'bottom', attributes: { val: 'double', sz: '12', space: '4', color: 'DC2626' } },
    ],
  },
  {
    id: 'box',
    label: '外框线',
    testId: 'border-box',
    previewClass: 'is-box',
    mode: 'replace',
    edges: [
      { edge: 'top', attributes: BOX_EDGE },
      { edge: 'left', attributes: BOX_EDGE },
      { edge: 'bottom', attributes: BOX_EDGE },
      { edge: 'right', attributes: BOX_EDGE },
    ],
  },
  {
    id: 'none',
    label: '无框线',
    testId: 'border-none',
    previewClass: 'is-none',
    mode: 'replace',
    edges: [],
  },
];

export interface ParagraphShadingSwatch {
  readonly hex: string | null;
  readonly label: string;
  readonly testId: string;
}

export const PARAGRAPH_SHADING_SWATCHES: readonly ParagraphShadingSwatch[] = [
  { hex: null, label: '无底纹', testId: 'shading-none' },
  { hex: 'F1F5F9', label: '云灰', testId: 'shading-F1F5F9' },
  { hex: 'EFF6FF', label: '浅蓝', testId: 'shading-EFF6FF' },
  { hex: 'FEFCE8', label: '淡黄', testId: 'shading-FEFCE8' },
  { hex: 'F0FDF4', label: '淡绿', testId: 'shading-F0FDF4' },
  { hex: 'FEF2F2', label: '淡红', testId: 'shading-FEF2F2' },
  { hex: 'FAF5FF', label: '淡紫', testId: 'shading-FAF5FF' },
];

export interface UnderlineStylePreset {
  readonly value: 'single' | 'double' | 'thick' | 'dotted' | 'dash' | 'dotDash' | 'wave' | 'none';
  readonly label: string;
  readonly testId: string;
  readonly cssClass: string;
}

export const UNDERLINE_STYLE_PRESETS: readonly UnderlineStylePreset[] = [
  { value: 'single', label: '单下划线', testId: 'u-single', cssClass: 'is-single' },
  { value: 'double', label: '双下划线', testId: 'u-double', cssClass: 'is-double' },
  { value: 'thick', label: '粗下划线', testId: 'u-thick', cssClass: 'is-thick' },
  { value: 'dotted', label: '点线', testId: 'u-dotted', cssClass: 'is-dotted' },
  { value: 'dash', label: '虚线', testId: 'u-dash', cssClass: 'is-dash' },
  { value: 'dotDash', label: '点划线', testId: 'u-dotDash', cssClass: 'is-dotDash' },
  { value: 'wave', label: '波浪线', testId: 'u-wave', cssClass: 'is-wave' },
  { value: 'none', label: '取消下划线', testId: 'u-none', cssClass: 'is-none' },
];

export interface CharSpacingPreset {
  readonly label: string;
  readonly pt: number;
  readonly twips: number;
  readonly testId: string;
}

export const CHAR_SPACING_PRESETS: readonly CharSpacingPreset[] = [
  { label: '标准 (0 磅)', pt: 0, twips: 0, testId: 'cspace-0' },
  { label: '紧缩 (-0.5 磅)', pt: -0.5, twips: -10, testId: 'cspace-neg05' },
  { label: '略宽 (+0.5 磅)', pt: 0.5, twips: 10, testId: 'cspace-pos05' },
  { label: '加宽 (+1 磅)', pt: 1, twips: 20, testId: 'cspace-pos1' },
  { label: '标题 (+2 磅)', pt: 2, twips: 40, testId: 'cspace-pos2' },
  { label: '特宽 (+3 磅)', pt: 3, twips: 60, testId: 'cspace-pos3' },
];
