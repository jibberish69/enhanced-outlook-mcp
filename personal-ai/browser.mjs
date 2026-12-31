import { createServer } from "node:http";
import { readFileSync } from "node:fs";
import { z } from "zod";
import { product } from "./product.mjs";
import { createReview, ReviewError } from "./review.mjs";
import { MAX_SOURCE } from "./ui/preview.mjs";

const routes = new Map(
  [
    ["/", ["index.html", "text/html"]],
    ["/view.css", ["view.css", "text/css"]],
    ["/view.mjs", ["view.mjs", "text/javascript"]],
    ["/preview.mjs", ["preview.mjs", "text/javascript"]],
  ].map(([path, [file, type]]) => [
    path,
    [
      readFileSync(new URL("ui/" + file, import.meta.url)),
      type + "; charset=utf-8",
    ],
  ]),
);

const revision = z.string().regex(/^[\w-]{32}$/);
const shareInput = product.presetsOnly
  ? { choice: z.union([z.literal(0), z.literal(1)]) }
  : { text: z.string().max(MAX_SOURCE) };
const commands = z.discriminatedUnion("action", [
  z.strictObject({ action: z.literal("pair") }),
  z.strictObject({ action: z.literal("view") }),
  z.strictObject({ action: z.literal("close"), revision }),
  z.strictObject({ action: z.literal("discard"), revision }),
  z.strictObject({
    action: z.literal("share"),
    revision,
    task: z.string().max(32),
    ...shareInput,
    approved: z.literal(true),
  }),
]);

const headers = {
  "Content-Security-Policy":
    "default-src 'none'; base-uri 'none'; frame-ancestors 'none'; form-action 'none'; script-src 'self'; style-src 'self'; connect-src 'self'; img-src 'self' data:",
  "Cache-Control": "private, no-store",
  "Cross-Origin-Resource-Policy": "same-origin",
  "Cross-Origin-Opener-Policy": "same-origin",
  "Permissions-Policy": "camera=(), microphone=(), geolocation=()",
  "Referrer-Policy": "no-referrer",
  "X-Content-Type-Options": "nosniff",
  "X-Frame-Options": "DENY",
  Connection: "close",
};
const MAX_BYTES = 80 * 1024;
async function readCommand(req) {
  const invalid = () =>
    new ReviewError(400, "Use the controls on the review page.");
  const large = () => new ReviewError(413, "The review request is too large.");
  if (Number(req.headers["content-length"]) > MAX_BYTES) throw large();
  let size = 0;
  const parts = [];
  for await (const chunk of req.iterator({ destroyOnReturn: false })) {
    size += chunk.length;
    if (size > MAX_BYTES) throw large();
    parts.push(chunk);
  }
  try {
    const body = new TextDecoder("utf-8", { fatal: true }).decode(
      Buffer.concat(parts),
    );
    return commands.parse(JSON.parse(body));
  } catch {
    throw invalid();
  }
}

export function createBrowser(clientName) {
  const review = createReview();
  let listener;
  let deadline;
  function close() {
    clearTimeout(deadline);
    review.clear();
    const current = listener;
    listener = undefined;
    current?.close();
    current?.closeIdleConnections();
  }
  function schedule() {
    clearTimeout(deadline);
    deadline = setTimeout(
      () => (review.remaining() > 0 ? schedule() : close()),
      review.remaining(),
    );
    deadline.unref();
  }

  async function serve(server, req, res) {
    const json = (status, data) => {
      res.writeHead(status, {
        ...headers,
        "Content-Type": "application/json; charset=utf-8",
      });
      res.end(JSON.stringify(data));
    };
    try {
      const address = server.address();
      if (listener !== server || !address)
        throw new ReviewError(410, "Review closed.");
      const host = "127.0.0.1:" + address.port;
      if (req.headers.host !== host)
        throw new ReviewError(403, "Local requests only.");
      // The static page contains no authorization or user state. A link
      // opened from another app can load it, but cannot read review data.
      const asset = routes.get(req.url);
      if (req.method === "GET" && asset) {
        res.writeHead(200, { ...headers, "Content-Type": asset[1] });
        res.end(asset[0]);
        return;
      }
      if (req.url !== "/review") throw new ReviewError(404, "Unknown page.");
      if (req.method !== "POST")
        throw new ReviewError(405, "Unsupported method.");
      const secret = req.headers["x-review-key"];
      if (
        req.headers.origin !== "http://" + host ||
        (req.headers["sec-fetch-site"] &&
          req.headers["sec-fetch-site"] !== "same-origin") ||
        !revision.safeParse(secret).success ||
        !/^application\/json(?:\s*;\s*charset=utf-8)?$/i.test(
          req.headers["content-type"] ?? "",
        )
      )
        throw new ReviewError(403, "This page could not be verified.");
      const command = await readCommand(req);
      if (listener !== server) throw new ReviewError(410, "Review closed.");
      const state =
        command.action === "pair"
          ? review.pair(secret)
          : command.action === "view"
            ? review.view(secret)
            : review.change(secret, command);
      json(200, { ...state, product, clientName });
      if (command.action === "close") close();
      else if (command.action !== "view") schedule();
    } catch (err) {
      if (err instanceof ReviewError) json(err.status, { error: err.message });
      else json(500, { error: "Unable to process this request." });
    }
  }

  async function open(task) {
    if (listener && !review.remaining()) close();
    const { ticket, expiresAt } = review.start(task);
    const server = createServer(
      { headersTimeout: 5000, requestTimeout: 10000, maxHeaderSize: 8192 },
      (req, res) => void serve(server, req, res),
    );
    listener = server;
    server.maxConnections = 24;
    server.setTimeout(10000, (socket) => socket.destroy());
    try {
      await new Promise((resolve, reject) => {
        server.once("error", reject);
        server.listen({ host: "127.0.0.1", port: 0, exclusive: true }, resolve);
      });
      server.unref();
      schedule();
      return {
        url: "http://127.0.0.1:" + server.address().port + "/#" + ticket,
        expiresAt,
      };
    } catch {
      close();
      throw new ReviewError(503, "The local review window could not start.");
    }
  }
  return { open, close, read: review.read, submit: review.submit };
}
