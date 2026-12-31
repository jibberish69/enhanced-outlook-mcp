import { readFileSync } from "node:fs";
import { z } from "zod";

const line = z.string().trim().min(1).max(500);
const task = z.strictObject({
  id: z.string().regex(/^[a-z][a-z0-9-]{0,31}$/),
  title: line,
  description: line,
  label: line,
  example: z.string().min(1).max(2000),
  alternative: z.string().min(1).max(2000).optional(),
  instruction: z.string().trim().min(1).max(1200),
});
const schema = z
  .strictObject({
    id: z.string().regex(/^[a-z][a-z0-9_]{1,17}$/),
    name: line,
    area: line,
    accent: z.enum(["plum", "marine", "pine", "cobalt", "rust"]),
    privacy: line,
    review: line,
    presetsOnly: z.boolean().optional(),
    tasks: z.array(task).min(2).max(6),
  })
  .refine((p) => new Set(p.tasks.map((t) => t.id)).size === p.tasks.length)
  .refine((p) => p.tasks.every((t) => !!t.alternative === !!p.presetsOnly));

export const product = schema.parse(
  JSON.parse(readFileSync(new URL("profile.json", import.meta.url), "utf8")),
);
export const tools = Object.fromEntries(
  ["check", "open_review", "get_request", "submit_draft"].map((name) => [
    name,
    product.id + "_" + name,
  ]),
);
export const firstPrompt =
  "Call " +
  tools.open_review +
  " and show me the local review link. Do not open it or enter any data for me.";
