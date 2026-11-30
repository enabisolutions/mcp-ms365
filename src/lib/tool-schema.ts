import { z } from 'zod';
import type { api } from '../generated/client.js';

type ToolEndpoint = (typeof api.endpoints)[number];

function unwrapOptional(schema: z.ZodTypeAny): { inner: z.ZodTypeAny; optional: boolean } {
  const def = (schema as { def?: { type?: string; innerType?: z.ZodTypeAny } }).def;
  if (def?.type === 'optional' || def?.type === 'default' || def?.type === 'nullable') {
    return { inner: def.innerType!, optional: true };
  }
  return { inner: schema, optional: false };
}

/**
 * JSON Schema for one parameter, in the shape a caller sends it (`io: 'input'`).
 * `unrepresentable: 'any'` keeps a stray transform or date from throwing; it
 * degrades to `{}` instead, which is what `z.any()` already produces.
 */
function toParamJsonSchema(schema: z.ZodTypeAny): Record<string, unknown> {
  const { $schema: _s, ...rest } = z.toJSONSchema(schema, {
    target: 'draft-7',
    io: 'input',
    unrepresentable: 'any',
    reused: 'inline',
  }) as Record<string, unknown>;
  return rest;
}

/**
 * Returns a JSON Schema describing every parameter a discovery tool accepts,
 * so an agent can construct a correctly-shaped `parameters` object for execute-tool.
 */
export function describeToolSchema(
  tool: ToolEndpoint,
  llmTip: string | undefined
): {
  name: string;
  method: string;
  path: string;
  description: string;
  llmTip?: string;
  parameters: Array<{
    name: string;
    in: 'Path' | 'Query' | 'Body' | 'Header';
    required: boolean;
    description?: string;
    schema: unknown;
  }>;
} {
  const params = (tool.parameters ?? []).map((p) => {
    const { inner, optional } = unwrapOptional(p.schema as z.ZodTypeAny);
    const isPath = p.type === 'Path';
    const schema = toParamJsonSchema(inner);
    return {
      name: p.name,
      in: p.type as 'Path' | 'Query' | 'Body' | 'Header',
      required: isPath || !optional,
      description: p.description,
      schema,
    };
  });

  return {
    name: tool.alias,
    method: tool.method.toUpperCase(),
    path: tool.path,
    description: tool.description ?? '',
    ...(llmTip ? { llmTip } : {}),
    parameters: params,
  };
}

interface UtilityDescriptor {
  name: string;
  method: string;
  path: string;
  description: string;
  buildSchema: (ctx: never) => Record<string, z.ZodTypeAny>;
}

// Params reported as `Query` (top-level): execute-tool passes `parameters`
// straight to utility.execute(); `Body` would mislead LLMs into nesting under `body`.
export function describeUtilityToolSchema<C>(
  utility: UtilityDescriptor & { buildSchema: (ctx: C) => Record<string, z.ZodTypeAny> },
  ctx: C
): {
  name: string;
  method: string;
  path: string;
  description: string;
  parameters: Array<{
    name: string;
    in: 'Query';
    required: boolean;
    description?: string;
    schema: unknown;
  }>;
} {
  const schemaMap = utility.buildSchema(ctx);
  const params = Object.entries(schemaMap).map(([name, zodSchema]) => {
    const { inner, optional } = unwrapOptional(zodSchema);
    const schema = toParamJsonSchema(inner);
    return {
      name,
      in: 'Query' as const,
      required: !optional,
      // zod 4 keeps `.describe()` on the schema it was called on, so
      // `.describe(..).optional()` leaves the wrapper without a description.
      description: zodSchema.description ?? inner.description,
      schema,
    };
  });
  return {
    name: utility.name,
    method: utility.method,
    path: utility.path,
    description: utility.description,
    parameters: params,
  };
}
