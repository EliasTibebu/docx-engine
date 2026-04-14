import { promises as fs } from 'node:fs';
import path from 'node:path';
import JSZip from 'jszip';
import { builder, deepClone, parser } from './xml-utils.js';
import type { RenderContext, RenderOptions, ValidationResult } from './types.js';
import {
  collectInsertDocTokens,
  collectScalarTokens,
  extractSingleInsertDocToken,
  getPathValue,
  renderTemplateString,
  toDisplayString,
} from './template-helpers.js';

const MAIN_PARTS = [
  'word/document.xml',
  'word/header1.xml',
  'word/header2.xml',
  'word/header3.xml',
  'word/footer1.xml',
  'word/footer2.xml',
  'word/footer3.xml',
];

const INSERT_DOC_PREFIX = 'word/afchunk';
const ALTCHUNK_REL_TYPE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk';

type XmlNode = Record<string, any>;

type InsertedDocPart = {
  key: string;
  partPath: string;
  relationshipId: string;
};

export class DocxTemplateEngine {
  async render(templateBuffer: Buffer, context: RenderContext, options: RenderOptions = {}): Promise<Buffer> {
    const zip = await JSZip.loadAsync(templateBuffer);
    const insertedDocParts = await this.materializeInsertDocs(zip, options);

    for (const part of MAIN_PARTS) {
      const entry = zip.file(part);
      if (!entry) continue;

      const xml = await entry.async('string');
      const renderedXml = this.renderXmlPart(xml, context, options, part === 'word/document.xml' ? insertedDocParts : []);
      zip.file(part, renderedXml);
    }

    if (insertedDocParts.length > 0) {
      await this.updateDocumentRelationships(zip, insertedDocParts);
      await this.updateContentTypes(zip, insertedDocParts);
    }

    return zip.generateAsync({ type: 'nodebuffer' });
  }

  async validate(templateBuffer: Buffer, context?: RenderContext, options: RenderOptions = {}): Promise<ValidationResult> {
    const zip = await JSZip.loadAsync(templateBuffer);
    const placeholders = new Set<string>();
    const unresolved = new Set<string>();
    const contentControls = new Set<string>();
    const insertDocs = new Set<string>();

    for (const part of MAIN_PARTS) {
      const entry = zip.file(part);
      if (!entry) continue;
      const xml = await entry.async('string');
      const parsed = parser.parse(xml) as XmlNode[];

      this.walk(parsed, (node) => {
        const text = this.extractTextFromNode(node);
        if (text) {
          for (const token of collectScalarTokens(text)) placeholders.add(token);
          for (const token of collectInsertDocTokens(text)) insertDocs.add(token);
          if (context) {
            for (const token of collectScalarTokens(text)) {
              if (getPathValue(context, token) === undefined) unresolved.add(token);
            }
          }
        }

        const tag = this.getContentControlTag(node);
        if (tag) {
          contentControls.add(tag);
          if (context && getPathValue(context, tag) === undefined) unresolved.add(tag);
        }
      });
    }

    if (options.insertDocs) {
      for (const token of insertDocs) {
        if (!(token in options.insertDocs)) unresolved.add(`insertDoc.${token}`);
      }
    }

    return {
      placeholders: [...placeholders].sort(),
      unresolved: [...unresolved].sort(),
      contentControls: [...contentControls].sort(),
      insertDocs: [...insertDocs].sort(),
    };
  }

  private renderXmlPart(xml: string, context: RenderContext, options: RenderOptions, insertedDocs: InsertedDocPart[]): string {
    const parsed = parser.parse(xml) as XmlNode[];
    const working = deepClone(parsed);

    this.renderContentControls(working, context, options);
    this.renderTextNodes(working, context, options);

    if (insertedDocs.length > 0) {
      this.replaceInsertDocParagraphs(working, insertedDocs, options);
    }

    return builder.build(working);
  }

  private renderTextNodes(nodes: XmlNode[], context: RenderContext, options: RenderOptions): void {
    this.walk(nodes, (node) => {
      const textNode = node['w:t'];
      if (typeof textNode === 'string') {
        node['w:t'] = this.safeRenderString(textNode, context, options);
      }
    });
  }

  private renderContentControls(nodes: XmlNode[], context: RenderContext, options: RenderOptions): void {
    this.walk(nodes, (node) => {
      const sdt = node['w:sdt'];
      if (!sdt || !Array.isArray(sdt)) return;

      const tag = this.getContentControlTag(node);
      if (!tag) return;

      const value = getPathValue(context, tag);
      if (value === undefined) {
        if (options.failOnMissing ?? true) {
          throw new Error(`Missing content control value for tag: ${tag}`);
        }
        return;
      }

      const contentIndex = sdt.findIndex((child: XmlNode) => child['w:sdtContent']);
      if (contentIndex < 0) return;

      const content = sdt[contentIndex]['w:sdtContent'];
      if (!Array.isArray(content)) return;

      const replacement = this.makeParagraphNodes(toDisplayString(value));
      sdt[contentIndex]['w:sdtContent'] = replacement;
    });
  }

  private replaceInsertDocParagraphs(nodes: XmlNode[], insertedDocs: InsertedDocPart[], options: RenderOptions): void {
    this.walkArrays(nodes, (items) => {
      for (let index = 0; index < items.length; index += 1) {
        const item = items[index];
        if (!item || typeof item !== 'object' || !('w:p' in item)) continue;

        const text = this.extractAllText(item);
        if (!text) continue;

        const token = extractSingleInsertDocToken(text);
        if (!token) continue;

        const insertedDoc = insertedDocs.find((entry) => entry.key === token);
        if (!insertedDoc) {
          if (options.failOnMissing ?? true) {
            throw new Error(`Missing insert document for token: insertDoc.${token}`);
          }
          continue;
        }

        items.splice(index, 1, {
          'w:altChunk': [
            {
              '@_r:id': insertedDoc.relationshipId,
            },
          ],
        });
      }
    });
  }

  private makeParagraphNodes(value: string): XmlNode[] {
    const lines = value.split(/\r?\n/);
    return lines.map((line) => ({
      'w:p': [
        {
          'w:r': [
            {
              'w:t': line,
            },
          ],
        },
      ],
    }));
  }

  private getContentControlTag(node: XmlNode): string | null {
    const sdt = node['w:sdt'];
    if (!sdt || !Array.isArray(sdt)) return null;

    const sdtPrNode = sdt.find((child: XmlNode) => child['w:sdtPr']);
    if (!sdtPrNode) return null;
    const props = sdtPrNode['w:sdtPr'];
    if (!Array.isArray(props)) return null;

    const tagNode = props.find((child: XmlNode) => child['w:tag']);
    const value = tagNode?.['w:tag']?.[0]?.['@_w:val'];
    return typeof value === 'string' ? value : null;
  }

  private extractTextFromNode(node: XmlNode): string {
    const textNode = node['w:t'];
    return typeof textNode === 'string' ? textNode : '';
  }

  private extractAllText(node: XmlNode): string {
    let text = '';
    this.walk([node], (current) => {
      const value = current['w:t'];
      if (typeof value === 'string') text += value;
    });
    return text;
  }

  private safeRenderString(input: string, context: RenderContext, options: RenderOptions): string {
    try {
      return renderTemplateString(input, context, options.failOnMissing ?? true);
    } catch (error) {
      if (options.removeUnresolvedTokens) {
        return input.replace(/\{\{[^}]+\}\}/g, '');
      }
      throw error;
    }
  }

  private async materializeInsertDocs(zip: JSZip, options: RenderOptions): Promise<InsertedDocPart[]> {
    const entries = Object.entries(options.insertDocs ?? {});
    if (entries.length === 0) return [];

    const insertedDocs: InsertedDocPart[] = [];

    for (let index = 0; index < entries.length; index += 1) {
      const [key, source] = entries[index];
      const binary = await this.readInsertDocSource(source);
      const partPath = `${INSERT_DOC_PREFIX}/${key}.docx`;
      const relationshipId = `rIdAltChunk${index + 1}`;
      zip.file(partPath, binary);
      insertedDocs.push({ key, partPath, relationshipId });
    }

    return insertedDocs;
  }

  private async readInsertDocSource(source: Buffer | string): Promise<Buffer> {
    if (Buffer.isBuffer(source)) {
      return source;
    }

    if (typeof source === 'string') {
      return fs.readFile(path.resolve(source));
    }

    throw new Error('Unsupported insert document source. Use a Buffer or file path string.');
  }

  private async updateDocumentRelationships(zip: JSZip, insertedDocs: InsertedDocPart[]): Promise<void> {
    const relsPath = 'word/_rels/document.xml.rels';
    const existing = zip.file(relsPath);
    if (!existing) {
      throw new Error('Missing document relationships part: word/_rels/document.xml.rels');
    }

    const xml = await existing.async('string');
    const parsed = parser.parse(xml) as XmlNode[];
    const relationshipsNode = parsed.find((node) => node.Relationships)?.Relationships;
    if (!Array.isArray(relationshipsNode)) {
      throw new Error('Invalid relationships part structure.');
    }

    const usedIds = new Set<string>();
    for (const child of relationshipsNode) {
      const relId = child?.Relationship?.[0]?.['@_Id'];
      if (typeof relId === 'string') usedIds.add(relId);
    }

    for (const insertedDoc of insertedDocs) {
      insertedDoc.relationshipId = this.ensureUniqueRelationshipId(insertedDoc.relationshipId, usedIds);
      relationshipsNode.push({
        Relationship: [
          {
            '@_Id': insertedDoc.relationshipId,
            '@_Type': ALTCHUNK_REL_TYPE,
            '@_Target': `afchunk/${path.posix.basename(insertedDoc.partPath)}`,
          },
        ],
      });
    }

    zip.file(relsPath, builder.build(parsed));
  }

  private async updateContentTypes(zip: JSZip, insertedDocs: InsertedDocPart[]): Promise<void> {
    const contentTypesPath = '[Content_Types].xml';
    const existing = zip.file(contentTypesPath);
    if (!existing) {
      throw new Error('Missing [Content_Types].xml');
    }

    const xml = await existing.async('string');
    const parsed = parser.parse(xml) as XmlNode[];
    const typesNode = parsed.find((node) => node.Types)?.Types;
    if (!Array.isArray(typesNode)) {
      throw new Error('Invalid content types structure.');
    }

    const existingParts = new Set<string>();
    for (const child of typesNode) {
      const partName = child?.Override?.[0]?.['@_PartName'];
      if (typeof partName === 'string') existingParts.add(partName);
    }

    for (const insertedDoc of insertedDocs) {
      const partName = `/${insertedDoc.partPath}`;
      if (existingParts.has(partName)) continue;
      typesNode.push({
        Override: [
          {
            '@_PartName': partName,
            '@_ContentType': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml',
          },
        ],
      });
    }

    zip.file(contentTypesPath, builder.build(parsed));
  }

  private ensureUniqueRelationshipId(baseId: string, usedIds: Set<string>): string {
    if (!usedIds.has(baseId)) {
      usedIds.add(baseId);
      return baseId;
    }

    let counter = 2;
    while (usedIds.has(`${baseId}_${counter}`)) {
      counter += 1;
    }
    const finalId = `${baseId}_${counter}`;
    usedIds.add(finalId);
    return finalId;
  }

  private walk(nodes: XmlNode[], visit: (node: XmlNode) => void): void {
    for (const node of nodes) {
      if (typeof node !== 'object' || node === null) continue;
      visit(node);
      for (const value of Object.values(node)) {
        if (Array.isArray(value)) {
          this.walk(value as XmlNode[], visit);
        }
      }
    }
  }

  private walkArrays(nodes: XmlNode[], visit: (nodes: XmlNode[]) => void): void {
    const traverse = (items: XmlNode[]) => {
      visit(items);
      for (const item of items) {
        if (typeof item !== 'object' || item === null) continue;
        for (const value of Object.values(item)) {
          if (Array.isArray(value)) {
            traverse(value as XmlNode[]);
          }
        }
      }
    };

    traverse(nodes);
  }
}
