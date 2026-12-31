import {
  readFileSync,
  readdirSync,
  lstatSync,
  mkdirSync,
  writeFileSync,
} from "node:fs";
import { join } from "node:path";
import { fileURLToPath } from "node:url";
import { zipSync, strToU8 } from "fflate";
import { product, tools, firstPrompt } from "./product.mjs";

const root = import.meta.dirname;
const name = product.id.replaceAll("_", "-") + "-personal-ai";
const { version, engines } = JSON.parse(
  readFileSync(join(root, "package.json"), "utf8"),
);
const lock = JSON.parse(readFileSync(join(root, "package-lock.json"), "utf8"));
const manifest = {
  manifest_version: "0.2",
  name,
  display_name: product.name + " · Personal AI",
  version,
  description:
    "Review approved notes in a local tab. Tasks include “" +
    product.tasks[0].title +
    "” and “" +
    product.tasks[1].title +
    "”.",
  long_description:
    product.privacy +
    " Use your signed-in desktop app to prepare one draft from the preview you approve. Provider terms and usage charges apply. " +
    firstPrompt,
  author: { name: "Personal AI contributors" },
  server: {
    type: "node",
    entry_point: "server.mjs",
    mcp_config: { command: "node", args: ["${__dirname}/server.mjs"] },
  },
  tools: [
    {
      name: tools.check,
      description: "List available tasks without sharing any notes.",
    },
    {
      name: tools.open_review,
      description: "Create a temporary review link on this computer.",
    },
    {
      name: tools.get_request,
      description: "Read the approved preview using a request ID.",
    },
    {
      name: tools.submit_draft,
      description: "Return one plain-text draft for human review.",
    },
  ],
  compatibility: { runtimes: { node: engines.node } },
};

// Copy only the companion and the ESM runtime files of its three locked
// dependencies. Never archive the project, the user's home or dev dependencies.
export function build() {
  const files = {
    "manifest.json": strToU8(JSON.stringify(manifest, null, 2) + "\n"),
  };
  function add(directory, file) {
    const full = join(root, directory, file);
    if (!lstatSync(full).isFile())
      throw new Error("Expected a regular file: " + file);
    files[directory ? directory + "/" + file : file] = readFileSync(full);
  }
  for (const file of [
    "product.mjs",
    "profile.json",
    "review.mjs",
    "browser.mjs",
    "server.mjs",
    "setup.mjs",
    "ui/index.html",
    "ui/view.css",
    "ui/view.mjs",
    "ui/preview.mjs",
  ])
    add("", file);
  for (const pkg of [
    "@modelcontextprotocol/core",
    "@modelcontextprotocol/server",
    "zod",
  ]) {
    const base = "node_modules/" + pkg;
    add(base, "package.json");
    add(base, "LICENSE");
    const installed = JSON.parse(files[base + "/package.json"].toString());
    if (
      installed.name !== pkg ||
      installed.version !== lock.packages[base].version
    )
      throw new Error(
        "Unexpected dependency. Run npm ci --ignore-scripts and try again.",
      );
    if (pkg === "zod") add(base, "index.js");
    for (const file of readdirSync(join(root, base), {
      recursive: true,
    }).sort()) {
      const normalized = file.replaceAll("\\", "/");
      if (/^(?:dist\/[\w.-]+\.mjs|v4\/[\w./-]+\.js)$/.test(normalized))
        add(base, normalized);
    }
  }
  return zipSync(files, { level: 6, mtime: new Date(2000, 0, 1) });
}

if (process.argv[1] === fileURLToPath(import.meta.url)) {
  const folder = join(root, "dist");
  mkdirSync(folder, { recursive: true });
  const output = join(folder, name + ".mcpb");
  writeFileSync(output, build());
  console.log("Unsigned local test bundle written to " + output);
  console.log(
    "Open it in an MCPB-compatible desktop app and review the tools.\n" +
      firstPrompt,
  );
}
