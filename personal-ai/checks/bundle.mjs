import { test } from "node:test";
import assert from "node:assert/strict";
import { unzipSync, strFromU8 } from "fflate";
import { build } from "../bundle.mjs";
import { tools, product } from "../product.mjs";

test("the desktop bundle contains only local runtime files, three dependencies and their licenses", () => {
  const zip = unzipSync(build());
  const manifest = JSON.parse(strFromU8(zip["manifest.json"]));
  assert.equal(manifest.server.type, "node");
  assert.deepEqual(manifest.server.mcp_config, {
    command: "node",
    args: ["${__dirname}/server.mjs"],
  });
  assert.deepEqual(
    manifest.tools.map((t) => t.name).sort(),
    Object.values(tools).sort(),
  );
  assert.deepEqual(JSON.parse(strFromU8(zip["profile.json"])), product);
  const paths = Object.keys(zip);
  assert.deepEqual(
    paths.filter((f) => !f.startsWith("node_modules/")).sort(),
    [
      "manifest.json",
      "profile.json",
      "browser.mjs",
      "product.mjs",
      "review.mjs",
      "server.mjs",
      "setup.mjs",
      "ui/view.css",
      "ui/index.html",
      "ui/view.mjs",
      "ui/preview.mjs",
    ].sort(),
  );
  for (const f of paths.filter((f) => f.startsWith("node_modules/"))) {
    assert.match(
      f,
      /^node_modules\/(?:zod|@modelcontextprotocol\/(?:core|server))\/(?:LICENSE|package\.json|dist\/[\w.-]+\.mjs|index\.js|v4\/[\w./-]+\.js)$/,
    );
    assert.ok(!f.includes(".."));
  }
  for (const pkg of [
    "zod",
    "@modelcontextprotocol/core",
    "@modelcontextprotocol/server",
  ]) {
    const folder = "node_modules/" + pkg + "/";
    assert.ok(zip[folder + "LICENSE"].length > 200);
    assert.equal(JSON.parse(strFromU8(zip[folder + "package.json"])).name, pkg);
  }
});
