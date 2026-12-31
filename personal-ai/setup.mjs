import { fileURLToPath } from "node:url";
import { product, firstPrompt } from "./product.mjs";

const executable = process.execPath;
const script = fileURLToPath(new URL("server.mjs", import.meta.url));
const name = product.id;
const json = JSON.stringify(
  {
    mcpServers: {
      [name]: { command: executable, args: [script, "--claude-desktop"] },
    },
  },
  null,
  2,
);
const toml = [
  "[mcp_servers." + name + "]",
  "command = " + JSON.stringify(executable),
  "args = " + JSON.stringify([script, "--codex"]),
].join("\n");
const quote = (s) =>
  "'" + s.replaceAll("'", process.platform === "win32" ? "''" : "'\\''") + "'";
const add =
  "codex mcp add " +
  name +
  " -- " +
  quote(executable) +
  " " +
  quote(script) +
  " --codex";

switch (process.argv[2]) {
  case "--json":
    console.log(json);
    break;
  case "--toml":
    console.log(toml);
    break;
  case "--prompt":
    console.log(firstPrompt);
    break;
  default:
    console.log("\n" + product.name + "  /  Personal AI\n");
    console.log(
      "Sign in to your desktop AI app. Choose ONE of these local configurations.\n",
    );
    console.log(
      "Codex CLI (" +
        (process.platform === "win32" ? "PowerShell" : "terminal") +
        ")\n" +
        add +
        "\n",
    );
    console.log("Or add this entry to Codex config.toml\n" + toml + "\n");
    console.log(
      "Claude Desktop · merge the named entry into mcpServers in your existing configuration\n" +
        json +
        "\n",
    );
    console.log(
      "Restart the app. Start a new chat and ask\n" + firstPrompt + "\n",
    );
    console.log(
      "No settings were changed. To disconnect later, remove the entry in your app or run codex mcp remove " +
        name +
        ".",
    );
}
