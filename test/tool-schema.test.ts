import { describe, expect, it, vi } from 'vitest';
import { z } from 'zod';
import { buildToolsRegistry, registerGraphTools } from '../src/graph-tools.js';
import { describeToolSchema, describeUtilityToolSchema } from '../src/lib/tool-schema.js';

const registry = buildToolsRegistry(false, true);

function schemaFor(name: string) {
  const entry = registry.get(name);
  if (!entry) throw new Error(`Registry missing ${name}`);
  return describeToolSchema(entry.tool, entry.config?.llmTip);
}

describe('describeToolSchema', () => {
  it('returns name, method, path, and parameters for a common tool', () => {
    const s = schemaFor('list-mail-messages');
    expect(s.name).toBe('list-mail-messages');
    expect(s.method).toBe('GET');
    expect(s.path).toContain('/me/messages');
    expect(Array.isArray(s.parameters)).toBe(true);
  });

  it('marks path parameters as required', () => {
    const s = schemaFor('get-mail-message');
    const pathParams = s.parameters.filter((p) => p.in === 'Path');
    expect(pathParams.length).toBeGreaterThan(0);
    for (const p of pathParams) expect(p.required).toBe(true);
  });

  it('emits JSON Schema objects (not Zod) for every parameter', () => {
    const s = schemaFor('send-mail');
    for (const p of s.parameters) {
      expect(p.schema).toBeDefined();
      expect(typeof p.schema).toBe('object');
      // Enabi fork: body schemas are intentionally z.any() (delegated to
      // Microsoft Graph for validation), which produces a permissive JSON
      // Schema without a `type`. Path/query params still carry types.
      if (p.in === 'Path' || p.in === 'Query') {
        expect(p.schema).toHaveProperty('type');
      }
    }
  });

  it('includes llmTip when the endpoint has one', () => {
    // Walk the registry for any tool with an llmTip — guard against registries without one
    const entry = [...registry.entries()].find(([, v]) => v.config?.llmTip)?.[1];
    if (!entry) return;
    const s = describeToolSchema(entry.tool, entry.config?.llmTip);
    expect(s.llmTip).toBeTruthy();
  });
});

describe('describeToolSchema optionality', () => {
  it('reports an optional query parameter as not required, with a typed JSON Schema', () => {
    const top = schemaFor('list-mail-messages').parameters.find((p) => p.name === 'top');
    expect(top).toBeDefined();
    expect(top!.required).toBe(false);
    expect(top!.schema).toHaveProperty('type');
    expect(top!.schema).not.toHaveProperty('$schema');
  });
});

describe('describeUtilityToolSchema', () => {
  const utility = {
    name: 'demo',
    method: 'GET',
    path: '/demo',
    description: 'demo utility',
    buildSchema: () => ({
      needed: z.string().describe('a required thing'),
      maybe: z.string().describe('an optional thing').optional(),
      fallback: z.boolean().default(false),
    }),
  };

  it('unwraps optional and default wrappers, keeping the inner description', () => {
    const { parameters } = describeUtilityToolSchema(utility, undefined);
    const byName = Object.fromEntries(parameters.map((p) => [p.name, p]));
    expect(byName.needed.required).toBe(true);
    expect(byName.maybe.required).toBe(false);
    expect(byName.fallback.required).toBe(false);
    // zod 4 leaves a described-then-optional wrapper without its own description
    expect(byName.maybe.description).toBe('an optional thing');
    expect(byName.maybe.schema).toMatchObject({ type: 'string', description: 'an optional thing' });
    expect(byName.fallback.schema).toMatchObject({ type: 'boolean' });
  });
});

describe('registered tool input schemas', () => {
  const calls: Array<[string, string, Record<string, z.ZodTypeAny>]> = [];
  const server = {
    tool: (name: string, description: string, shape: Record<string, z.ZodTypeAny>) => {
      calls.push([name, description, shape]);
    },
  };
  registerGraphTools(server as never, { graphRequest: vi.fn() } as never);

  it('leaves the generated z.any() body param optional (zod 4 requires bare any keys)', () => {
    const withBody = calls.filter(([, , shape]) => 'body' in shape);
    expect(withBody.length).toBeGreaterThan(0);
    for (const [name, , shape] of withBody) {
      expect(shape.body.safeParse(undefined).success, `${name} body`).toBe(true);
      expect(z.object({ body: shape.body }).safeParse({}).success, `${name} body key`).toBe(true);
      expect(z.toJSONSchema(z.object(shape), { io: 'input' }).required ?? []).not.toContain('body');
    }
  });
});
