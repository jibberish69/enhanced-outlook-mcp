import { test } from "node:test";
import assert from "node:assert/strict";
import { fileURLToPath } from "node:url";
import { request as httpRequest } from "node:http";
import { Client } from "@modelcontextprotocol/client";
import { StdioClientTransport } from "@modelcontextprotocol/client/stdio";
import { product, tools } from "../product.mjs";
import { preview } from "../ui/preview.mjs";

async function connect(t) {
  const client = new Client({ name: "companion-test", version: "1.0.0" });
  const args = [
    fileURLToPath(new URL("../server.mjs", import.meta.url)),
    "--claude-desktop",
  ];
  const transport = new StdioClientTransport({
    command: process.execPath,
    args,
    stderr: "pipe",
    env: {},
  });
  let stderr = "";
  transport.stderr.on("data", (chunk) => {
    stderr += chunk;
  });
  t.after(async () => {
    await client.close();
    assert.equal(stderr, "");
  });
  await client.connect(transport);
  const call = (name, input = {}) =>
    client.callTool({ name, arguments: input });
  async function open(input) {
    const result = await call(tools.open_review, input);
    assert.ok(!result.isError);
    const u = new URL(result.structuredContent.url);
    assert.equal(u.hostname, "127.0.0.1");
    assert.equal(u.protocol, "http:");
    assert.equal(u.pathname, "/");
    assert.equal(u.search, "");
    assert.match(u.hash, /^#[\w-]{32}$/);
    const post = async (key, body, overrides = {}) => {
      const response = await fetch(u.origin + "/review", {
        method: "POST",
        headers: {
          "content-type": "application/json",
          origin: u.origin,
          "x-review-key": key,
          ...overrides,
        },
        body: typeof body === "string" ? body : JSON.stringify(body),
        signal: AbortSignal.timeout(4000),
      });
      assert.match(response.headers.get("cache-control"), /no-store/);
      assert.equal(response.headers.get("access-control-allow-origin"), null);
      return { status: response.status, data: await response.json() };
    };
    return { origin: u.origin, ticket: u.hash.slice(1), post };
  }
  return { client, call, open };
}

test("MCP advertises only four bounded tools and a content-free status check", async (t) => {
  const { client, call } = await connect(t);
  assert.deepEqual(Object.keys(client.getServerCapabilities()), ["tools"]);
  const catalog = (await client.listTools()).tools;
  assert.deepEqual(
    catalog.map((tool) => tool.name).sort(),
    Object.values(tools).sort(),
  );
  for (const { inputSchema, annotations } of catalog) {
    assert.equal(inputSchema.additionalProperties, false);
    assert.equal(annotations.openWorldHint, false);
  }
  const checked = await call(tools.check);
  assert.deepEqual(checked.structuredContent, {
    product: product.name,
    tasks: product.tasks.map(({ id, title }) => ({ id, title })),
  });
  for (const [name, input] of [
    [tools.check, { unexpected: "x" }],
    [tools.open_review, { task: "unlisted" }],
    [tools.get_request, { requestId: "wrong" }],
    [
      tools.submit_draft,
      { requestId: "x".repeat(32), draft: "x".repeat(16001) },
    ],
  ])
    assert.equal((await call(name, input)).isError, true);
});

test("only the local page with the correct one-use ticket can pair", async (t) => {
  const { open, call } = await connect(t);
  const { origin, ticket, post } = await open();
  assert.equal((await call(tools.open_review)).isError, true);
  for (const path of ["/", "/view.css", "/view.mjs", "/preview.mjs"]) {
    const response = await fetch(origin + path);
    assert.equal(response.status, 200);
    assert.match(
      response.headers.get("content-security-policy"),
      /frame-ancestors 'none'/,
    );
    assert.equal(response.headers.get("referrer-policy"), "no-referrer");
    assert.match(response.headers.get("cache-control"), /no-store/);
    assert.ok(!(await response.text()).includes(ticket));
  }
  for (const path of ["/profile.json", "/server.mjs", "/review?key=x"])
    assert.equal((await fetch(origin + path)).status, 404);
  assert.equal((await fetch(origin + "/review")).status, 405);
  assert.equal(
    (await fetch(origin + "/review", { method: "OPTIONS" })).status,
    405,
  );
  const badHost = await new Promise((resolve, reject) => {
    const r = httpRequest(
      origin + "/",
      { headers: { host: "example.invalid" } },
      (res) => {
        res.resume();
        resolve(res.statusCode);
      },
    );
    r.on("error", reject);
    r.end();
  });
  assert.equal(badHost, 403);
  const pair = { action: "pair" };
  for (const headers of [
    { origin: "http://example.invalid" },
    { "sec-fetch-site": "cross-site" },
    { "content-type": "text/plain" },
    { origin: "null" },
  ])
    assert.equal((await post(ticket, pair, headers)).status, 403);
  assert.equal((await post("short", pair)).status, 403);
  assert.equal((await post("x".repeat(32), pair)).status, 410);
  assert.equal((await post(ticket, "oops")).status, 400);
  assert.equal((await post(ticket, "x".repeat(82000))).status, 413);
  assert.equal((await post(ticket, { ...pair, extra: true })).status, 400);
  const attempts = await Promise.all([post(ticket, pair), post(ticket, pair)]);
  assert.deepEqual(attempts.map((x) => x.status).sort(), [200, 410]);
  const { browser, revision, clientName } = attempts.find(
    (x) => x.status === 200,
  ).data;
  assert.equal(clientName, "Claude Desktop");
  assert.equal((await post(ticket, { action: "view" })).status, 410);
  assert.equal(
    (await post(browser, { action: "close", revision })).data.closed,
    true,
  );
  await assert.rejects(
    fetch(origin + "/", { signal: AbortSignal.timeout(1500) }),
  );
});

test("the client can exchange only an explicitly approved preview and one draft", async (t) => {
  const { open, call } = await connect(t);
  for (const item of product.tasks) {
    const { post, ticket } = await open({ task: item.id });
    const { data: page } = await post(ticket, { action: "pair" });
    assert.equal(page.taskId, item.id);
    assert.equal(page.request, null);
    const text = preview(item.example).text;
    const { browser, revision } = page;
    const share = {
      action: "share",
      task: item.id,
      revision,
      ...(product.presetsOnly ? { choice: 0 } : { text }),
      approved: true,
    };
    for (const invalid of [
      { choice: 2 },
      { approved: false },
      { approved: undefined },
      { text: "Notes [PRIVATE]hidden[/PRIVATE]" },
      { text: " " },
      { task: "unlisted" },
      { text: "x".repeat(12001) },
    ])
      assert.equal((await post(browser, { ...share, ...invalid })).status, 400);
    const attempts = await Promise.all([
      post(browser, share),
      post(browser, share),
    ]);
    assert.deepEqual(attempts.map((x) => x.status).sort(), [200, 409]);
    const current = attempts.find((x) => x.status === 200).data;
    const requestId = current.request.id;
    const read = () => call(tools.get_request, { requestId });
    const submit = (draft) => call(tools.submit_draft, { requestId, draft });
    assert.equal((await submit("Too early")).isError, true);
    assert.equal(
      (await call(tools.get_request, { requestId: browser })).isError,
      true,
    );
    assert.ok(!JSON.stringify(await call(tools.check)).includes(requestId));
    const approved = (await read()).structuredContent;
    assert.equal(approved.source, text);
    assert.equal(approved.task, item.id);
    assert.ok(approved.instructions.includes(item.instruction));
    assert.equal(
      (await post(browser, { action: "view" })).data.request.read,
      true,
    );
    const replies = await Promise.all([
      submit("Draft one"),
      submit("Draft two"),
    ]);
    assert.equal(replies.filter((r) => r.isError).length, 1);
    assert.equal((await read()).isError, true);
    const returned = (await post(browser, { action: "view" })).data;
    assert.ok(["Draft one", "Draft two"].includes(returned.request.draft));
    assert.equal(
      (await post(browser, { action: "discard", revision: current.revision }))
        .status,
      409,
    );
    const fresh = (
      await post(browser, { action: "discard", revision: returned.revision })
    ).data;
    assert.equal(fresh.request, null);
    const retry = (await post(browser, { ...share, revision: fresh.revision }))
      .data;
    const newId = retry.request.id;
    assert.notEqual(newId, requestId);
    assert.equal((await submit("Late")).isError, true);
    assert.equal(
      (await post(browser, { action: "close", revision: retry.revision })).data
        .closed,
      true,
    );
    assert.equal(
      (await call(tools.get_request, { requestId: newId })).isError,
      true,
    );
  }
});
