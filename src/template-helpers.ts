import type { JsonValue, Primitive, RenderContext } from './types.js';

export function getPathValue(source: unknown, path: string): JsonValue {
  if (!path) return undefined;
  const parts = path.split('.');
  let current: any = source;

  for (const part of parts) {
    if (current === null || current === undefined) return undefined;
    current = current[part];
  }

  return current as JsonValue;
}

export function toDisplayString(value: JsonValue): string {
  if (value === null || value === undefined) return '';
  if (typeof value === 'string') return value;
  if (typeof value === 'number' || typeof value === 'boolean') return String(value);
  return JSON.stringify(value);
}

export function isTruthy(value: JsonValue): boolean {
  if (Array.isArray(value)) return value.length > 0;
  return Boolean(value);
}

export function replaceScalarTokens(input: string, context: RenderContext, failOnMissing = true): string {
  return input.replace(/\{\{\s*([a-zA-Z0-9_.]+)\s*\}\}/g, (_m, token: string) => {
    const value = getPathValue(context, token);
    if (value === undefined) {
      if (failOnMissing) {
        throw new Error(`Missing value for token: ${token}`);
      }
      return _m;
    }
    return toDisplayString(value);
  });
}

export function renderTemplateString(input: string, context: RenderContext, failOnMissing = true): string {
  let output = input;

  output = output.replace(/\{\{#if\s+([a-zA-Z0-9_.]+)\s*\}\}([\s\S]*?)\{\{\/if\}\}/g, (_m, token: string, block: string) => {
    const value = getPathValue(context, token);
    return isTruthy(value) ? renderTemplateString(block, context, failOnMissing) : '';
  });

  output = output.replace(/\{\{#each\s+([a-zA-Z0-9_.]+)\s*\}\}([\s\S]*?)\{\{\/each\}\}/g, (_m, token: string, block: string) => {
    const value = getPathValue(context, token);
    if (!Array.isArray(value)) return '';

    return value
      .map((item, index) => {
        const rowContext: RenderContext = {
          ...context,
          this: item,
          $index: index,
          ...(typeof item === 'object' && item !== null ? (item as Record<string, JsonValue>) : {}),
        };
        return renderTemplateString(block, rowContext, failOnMissing);
      })
      .join('');
  });

  return replaceScalarTokens(output, context, failOnMissing);
}

export function collectScalarTokens(input: string): string[] {
  const tokens = new Set<string>();
  const regex = /\{\{\s*([a-zA-Z0-9_.]+)\s*\}\}/g;
  let match: RegExpExecArray | null;
  while ((match = regex.exec(input)) !== null) {
    tokens.add(match[1]);
  }
  return [...tokens];
}

export function collectInsertDocTokens(input: string): string[] {
  const tokens = new Set<string>();
  const regex = /\{\{\s*insertDoc\.([a-zA-Z0-9_-]+)\s*\}\}/g;
  let match: RegExpExecArray | null;
  while ((match = regex.exec(input)) !== null) {
    tokens.add(match[1]);
  }
  return [...tokens];
}

export function extractSingleInsertDocToken(input: string): string | null {
  const match = input.match(/^\s*\{\{\s*insertDoc\.([a-zA-Z0-9_-]+)\s*\}\}\s*$/);
  return match ? match[1] : null;
}

export function isPrimitive(value: JsonValue): value is Primitive {
  return value === null || ['string', 'number', 'boolean', 'undefined'].includes(typeof value);
}
