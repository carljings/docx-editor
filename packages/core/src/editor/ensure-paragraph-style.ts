import type { EnsureParagraphStyleSpec } from '../contracts/document.ts';
import type { OoxmlElement } from '../store/package/ooxml-tree.ts';
import type { OoxmlPackage } from '../store/package/ooxml-package.ts';
import {
  attributeOf,
  defaultStyleIdOf,
  ensureStyleDefinition,
  styleElementsOf,
} from '../store/package/style-definition-edit.ts';
import { lineSpacingAttributes } from './paragraph-format-write.ts';

/**
 * Whether `stylesRoot` defines a paragraph style `styleId` that directly carries `<w:ind>`.
 */
export function styleDefinesIndent(stylesRoot: OoxmlElement | null, styleId: string): boolean {
  if (!stylesRoot) return false;
  for (const style of styleElementsOf(stylesRoot)) {
    if (attributeOf(style, 'type') !== 'paragraph') continue;
    if (attributeOf(style, 'styleId') !== styleId) continue;
    for (const child of style.children) {
      if (child.kind === 'textValue' || child.localName !== 'pPr') continue;
      for (const prop of child.children) {
        if (prop.kind !== 'textValue' && prop.localName === 'ind') return true;
      }
    }
  }
  return false;
}

/**
 * Materialize a missing paragraph style definition (such as `Heading1`..`Heading4` or `Normal`)
 * into `/word/styles.xml` when applying a heading/body style on a document that does not define it.
 */
export function ensureParagraphStyleDefinition(
  styleId: string,
  spec: EnsureParagraphStyleSpec
): (pkg: OoxmlPackage) => OoxmlPackage {
  return ensureStyleDefinition(styleId, (element, stylesRoot) => {
    const defaultId = defaultStyleIdOf(stylesRoot, 'paragraph');
    const isNormal = spec.name.trim().toLowerCase() === 'normal';
    const isHeading =
      typeof spec.outlineLevel === 'number' &&
      Number.isInteger(spec.outlineLevel) &&
      spec.outlineLevel >= 0 &&
      spec.outlineLevel <= 8;

    const styleAttrs: Record<string, string> = { type: 'paragraph', styleId };
    if (isNormal && !defaultId) styleAttrs.default = '1';

    const styleChildren: OoxmlElement[] = [element('name', { val: spec.name })];
    if (!isNormal && defaultId && defaultId !== styleId) {
      styleChildren.push(element('basedOn', { val: defaultId }));
    }
    if (isHeading && defaultId && defaultId !== styleId) {
      styleChildren.push(element('next', { val: defaultId }));
    }
    styleChildren.push(element('uiPriority', { val: isNormal ? '0' : isHeading ? '9' : '1' }));
    styleChildren.push(element('qFormat'));

    const pPrChildren: OoxmlElement[] = [];
    if (spec.keepNext) pPrChildren.push(element('keepNext'));
    if (spec.keepLines) pPrChildren.push(element('keepLines'));

    const spacingAttrs: Record<string, string> = {};
    if (typeof spec.spaceBeforePt === 'number' && Number.isFinite(spec.spaceBeforePt)) {
      spacingAttrs.before = String(Math.max(0, Math.round(spec.spaceBeforePt * 20)));
      spacingAttrs.beforeAutospacing = '0';
    }
    if (typeof spec.spaceAfterPt === 'number' && Number.isFinite(spec.spaceAfterPt)) {
      spacingAttrs.after = String(Math.max(0, Math.round(spec.spaceAfterPt * 20)));
      spacingAttrs.afterAutospacing = '0';
    }
    if (spec.lineSpacing) {
      const ls = lineSpacingAttributes(spec.lineSpacing);
      if (ls.line) spacingAttrs.line = ls.line;
      if (ls.lineRule) spacingAttrs.lineRule = ls.lineRule;
    }
    if (Object.keys(spacingAttrs).length > 0) {
      pPrChildren.push(element('spacing', spacingAttrs));
    }

    if (
      spec.indentFirstLineTwips !== undefined ||
      spec.indentFirstLineChars !== undefined
    ) {
      const indAttrs: Record<string, string> = { left: '0', right: '0' };
      if (typeof spec.indentFirstLineTwips === 'number' && Number.isFinite(spec.indentFirstLineTwips)) {
        indAttrs.firstLine = String(Math.max(0, Math.round(spec.indentFirstLineTwips)));
      }
      if (
        typeof spec.indentFirstLineChars === 'number' &&
        Number.isFinite(spec.indentFirstLineChars) &&
        spec.indentFirstLineChars > 0
      ) {
        indAttrs.firstLineChars = String(Math.round(spec.indentFirstLineChars));
      }
      pPrChildren.push(element('ind', indAttrs));
    }

    if (spec.alignment) {
      pPrChildren.push(
        element('jc', { val: spec.alignment === 'justify' ? 'both' : spec.alignment })
      );
    }

    if (isHeading) {
      pPrChildren.push(element('outlineLvl', { val: String(spec.outlineLevel) }));
    }

    if (pPrChildren.length > 0) {
      styleChildren.push(element('pPr', {}, pPrChildren));
    }

    const rPrChildren: OoxmlElement[] = [];
    if (spec.fontFamily) {
      const latin = spec.asciiFontFamily ?? spec.fontFamily;
      rPrChildren.push(
        element('rFonts', {
          ascii: latin,
          hAnsi: latin,
          eastAsia: spec.fontFamily,
          cs: latin,
        })
      );
    }
    if (spec.bold === true) {
      rPrChildren.push(element('b'), element('bCs'));
    } else if (spec.bold === false) {
      rPrChildren.push(element('b', { val: '0' }), element('bCs', { val: '0' }));
    }
    if (spec.italic === true) {
      rPrChildren.push(element('i'), element('iCs'));
    } else if (spec.italic === false) {
      rPrChildren.push(element('i', { val: '0' }), element('iCs', { val: '0' }));
    }
    if (spec.color && /^[0-9a-fA-F]{6}$/.test(spec.color)) {
      rPrChildren.push(element('color', { val: spec.color.toUpperCase() }));
    }
    if (typeof spec.fontSizePt === 'number' && Number.isFinite(spec.fontSizePt) && spec.fontSizePt > 0) {
      const halfPt = String(Math.round(spec.fontSizePt * 2));
      rPrChildren.push(element('sz', { val: halfPt }), element('szCs', { val: halfPt }));
    }

    if (rPrChildren.length > 0) {
      styleChildren.push(element('rPr', {}, rPrChildren));
    }

    return element('style', styleAttrs, styleChildren);
  });
}
