export type Primitive = string | number | boolean | null | undefined;

export type JsonValue = Primitive | JsonValue[] | { [key: string]: JsonValue };

export interface RenderContext {
  sys?: Record<string, JsonValue>;
  pe?: Record<string, JsonValue>;
  [key: string]: JsonValue;
}

export interface RenderOptions {
  failOnMissing?: boolean;
  removeUnresolvedTokens?: boolean;
  insertDocs?: Record<string, Buffer | string>;
}

export interface ValidationResult {
  placeholders: string[];
  unresolved: string[];
  contentControls: string[];
  insertDocs: string[];
}
