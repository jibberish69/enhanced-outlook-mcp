import { test } from "node:test";
import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { fileURLToPath } from "node:url";
import { createReview, ReviewError } from "../review.mjs";
import { product, tools, firstPrompt } from "../product.mjs";
import {
  preview,
  MAX_SOURCE,
  MAX_DRAFT,
  DEADLINE_MINUTES,
} from "../ui/preview.mjs";

const task = product.tasks[0].id;
const minute = 60000;
const rejected = (fn, status = 410) =>
  assert.throws(fn, (e) => e instanceof ReviewError && e.status === status);
function session() {
  let time = 1000;
  const review = createReview(() => time);
  const { ticket } = review.start();
  const page = review.pair(ticket);
  const share = {
    action: "share",
    revision: page.revision,
    task,
    ...(product.presetsOnly ? { choice: 0 } : { text: "One fact." }),
    approved: true,
  };
  return {
    review,
    page,
    share,
    advance: (ms) => {
      time += ms;
    },
  };
}

test("setup emits absolute paths for both hosts and a product-specific prompt", () => {
  const run = (arg) =>
    execFileSync(
      process.execPath,
      [fileURLToPath(new URL("../setup.mjs", import.meta.url)), arg],
      { encoding: "utf8" },
    ).trim();
  const script = fileURLToPath(new URL("../server.mjs", import.meta.url));
  assert.deepEqual(JSON.parse(run("--json")), {
    mcpServers: {
      [product.id]: {
        command: process.execPath,
        args: [script, "--claude-desktop"],
      },
    },
  });
  assert.equal(
    run("--toml"),
    "[mcp_servers." +
      product.id +
      "]\ncommand = " +
      JSON.stringify(process.execPath) +
      "\nargs = " +
      JSON.stringify([script, "--codex"]),
  );
  assert.equal(run("--prompt"), firstPrompt);
  assert.ok(firstPrompt.includes(tools.open_review));
  assert.ok(
    Object.values(tools).every(
      (name) => ("mcp__" + product.id + "__" + name).length <= 64,
    ),
  );
});

test("private and privileged passages stay out of an idempotent preview", () => {
  const result = preview(
    "  First[PrIvAtE]secret\n[/private] then [PRIVILEGED]two[/PRIVILEGED] last. ",
  );
  assert.deepEqual(result, {
    text: "First[REDACTED] then [REDACTED] last.",
    count: 2,
  });
  assert.equal(preview(result.text).text, result.text);
  assert.equal(
    preview("Note: [PRIVATE]password=abcdefg[/PRIVATE]").text,
    "Note: [REDACTED]",
  );
  assert.equal(preview("x".repeat(MAX_SOURCE)).text.length, MAX_SOURCE);
});

test("incomplete tags, common credentials, empty and oversized notes fail closed", () => {
  for (const sample of [
    null,
    " ",
    "[PRIVATE]all[/PRIVATE]",
    "[REDACTED]",
    "abc [private]x",
    "abc [/PRIVATE]",
    "a [private]1[/privileged]",
    "a [private]b[private]c[/private][/private]",
    "a [ private ]b[ / private ]",
    "bad PRIVATE]text",
    "Hidden \u2067direction",
    "binary\u0000",
    "test\u200b",
    "a\udfff",
    "x".repeat(MAX_SOURCE + 1),
    "api_key = abcd",
    "Bearer " + "a".repeat(28),
    "sk-" + "x".repeat(28),
    "-----BEGIN PRIVATE KEY-----",
  ])
    assert.ok(preview(sample).error);
});

test("pairing link is single-use and expires at the five minute boundary", () => {
  let time = 0;
  const r = createReview(() => time);
  rejected(() => r.start("unlisted"), 400);
  const { ticket, expiresAt } = r.start();
  assert.equal(expiresAt, 5 * minute);
  rejected(() => r.start(), 409);
  rejected(() => r.pair(ticket + "?"));
  time = expiresAt;
  rejected(() => r.pair(ticket));
  const current = r.start(product.tasks[1].id);
  const paired = r.pair(current.ticket);
  assert.equal(paired.taskId, product.tasks[1].id);
  rejected(() => r.pair(current.ticket));
  rejected(() => r.view(current.ticket));
  assert.notEqual(paired.browser, current.ticket);
  assert.equal(paired.request, null);
  time = paired.expiresAt;
  rejected(() => r.view(paired.browser));
  assert.equal(r.remaining(), 0);
});

test("approval covers exact redacted text, chosen task and current revision", () => {
  const { review: r, page, share } = session();
  rejected(() => r.change("wrong", share));
  rejected(() => r.change(page.browser, { ...share, revision: "stale" }), 409);
  for (const changes of [
    { approved: false },
    { task: "unknown" },
    { text: " " },
    { text: " trimmed " },
    { text: "public [private]hidden[/private]" },
  ]) {
    rejected(() => r.change(page.browser, { ...share, ...changes }), 400);
  }
  assert.equal(r.view(page.browser).request, null);
  const active = r.change(page.browser, share);
  rejected(() => r.change(page.browser, share), 409);
  rejected(
    () => r.change(page.browser, { ...share, revision: active.revision }),
    409,
  );
  assert.ok(active.request.prompt.includes(active.request.id));
  assert.ok(!active.request.prompt.includes(active.request.source));
  rejected(() => r.read(page.browser));
  rejected(() => r.read(active.request.id.slice(1)));
});

test("each profile task can return exactly one valid plain-text draft after a read", () => {
  for (const item of product.tasks) {
    const { review: r, page, share } = session();
    const text = preview(item.example).text;
    assert.ok(text);
    const state = r.change(page.browser, {
      ...share,
      ...(product.presetsOnly ? { choice: 0 } : { text }),
      task: item.id,
    });
    const { id } = state.request;
    rejected(() => r.submit(id, "premature"), 409);
    const read = r.read(id);
    assert.equal(read.task, item.id);
    assert.equal(read.source, text);
    assert.ok(read.instructions.includes(item.instruction));
    assert.ok(r.view(page.browser).request.read);
    for (const value of [
      null,
      " ",
      "nul\u0000",
      "\u202e.",
      "x".repeat(MAX_DRAFT + 1),
    ])
      rejected(() => r.submit(id, value), 400);
    const draft = "<img src=x> plain text\nline 2";
    assert.deepEqual(Object.keys(r.submit(id, draft)), ["status"]);
    rejected(() => r.submit(id, "duplicate"));
    rejected(() => r.read(id));
    const now = r.view(page.browser);
    assert.equal(now.request.draft, draft);
    rejected(
      () =>
        r.change(page.browser, { action: "discard", revision: state.revision }),
      409,
    );
    r.change(page.browser, { action: "close", revision: now.revision });
    rejected(() => r.view(page.browser));
  }
});

test("each enabled input mode rejects unapproved data", () => {
  const { review: r, page, share } = session();
  if (product.presetsOnly) {
    for (const item of product.tasks) assert.ok(preview(item.alternative).text);
    for (const extra of [
      { choice: 2 },
      { choice: 0, text: "unapproved" },
      { choice: undefined, text: "live notes" },
    ])
      rejected(() => r.change(page.browser, { ...share, ...extra }), 400);
    const active = r.change(page.browser, { ...share, choice: 1 });
    assert.equal(
      r.read(active.request.id).source,
      preview(product.tasks[0].alternative).text,
    );
  } else {
    rejected(() => r.change(page.browser, { ...share, text: "   " }), 400);
    const active = r.change(page.browser, {
      ...share,
      text: "Visible. [REDACTED]",
    });
    assert.equal(r.read(active.request.id).source, "Visible. [REDACTED]");
  }
});

test("cancellation, retry and process isolation prevent cross-request reuse", () => {
  const { review: r, page, share } = session();
  const current = r.change(page.browser, share);
  const { id } = current.request;
  const other = session();
  rejected(() => other.review.read(id));
  rejected(() => other.review.view(page.browser));
  r.read(id);
  const next = r.change(page.browser, {
    action: "discard",
    revision: current.revision,
  });
  assert.equal(next.request, null);
  const replacement = r.change(page.browser, {
    ...share,
    revision: next.revision,
  });
  assert.notEqual(id, replacement.request.id);
  rejected(() => r.read(id));
  rejected(() => r.submit(id, "late"));
  assert.equal(r.view(page.browser).request.draft, null);
  r.clear();
  rejected(() => r.read(replacement.request.id));
});

test("the shared deadline covers reading, returning and reviewing, with no sliding extension", () => {
  for (const returned of [true, false]) {
    const { review: r, page, share, advance } = session();
    advance(2 * minute);
    const { request } = r.change(page.browser, share);
    advance(DEADLINE_MINUTES * minute - 1);
    r.read(request.id);
    if (returned) r.submit(request.id, "Just in time.");
    assert.equal(r.remaining(), 1);
    advance(1);
    rejected(() => r.view(page.browser));
    rejected(() => r.read(request.id));
    rejected(() => r.submit(request.id, "late"));
    const next = r.start();
    assert.equal(r.pair(next.ticket).request, null);
    rejected(() => r.view(page.browser));
  }
});
