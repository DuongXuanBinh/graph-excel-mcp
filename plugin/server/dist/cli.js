#!/usr/bin/env node
// Entry point:
//   graph-excel-mcp            serve MCP over stdio
//   graph-excel-mcp login      sign in from a terminal
//   graph-excel-mcp tools [name]         list the tools, or show one tool's arguments
//   graph-excel-mcp call <tool> [json|-] call one tool from a shell, without an MCP client (- reads the JSON from stdin)
//   graph-excel-mcp config     print ready-to-paste setup for Claude Code, Codex, Claude Desktop and Cursor
//   graph-excel-mcp setup      copy the graph-excel skill into ~/.agents/skills (Codex, Cursor), ~/.claude/skills, ~/.codex/skills
//   graph-excel-mcp addin-manifest   print where the Excel add-in manifest is (file in the package and its public URL)
import { cliLogin } from "./graph.js";
import { callTool, serve, toolsText } from "./mcp.js";
import { addinManifestText, configText, installSkill } from "./setup.js";
const [cmd, name, input] = process.argv.slice(2);
const exit = (e) => {
    // Node's fetch only says "fetch failed"; the reason (ENOTFOUND, ECONNREFUSED, ...) is in the cause.
    const reason = e.cause?.code;
    console.error(reason ? `${e.message} (${reason})` : e.message);
    process.exitCode = 1;
};
async function call() {
    if (!name)
        throw new Error("Usage: graph-excel-mcp call <tool> [json|-]");
    let json = input;
    if (input === "-") {
        json = "";
        process.stdin.setEncoding("utf8");
        for await (const chunk of process.stdin)
            json += chunk;
    }
    console.log(JSON.stringify(await callTool(name, json?.replace(/^\uFEFF/, "")), null, 2)); // files saved on Windows may start with a BOM
}
if (cmd === "login") {
    cliLogin().catch(exit);
}
else if (cmd === "tools") {
    try {
        console.log(toolsText(name));
    }
    catch (e) {
        exit(e);
    }
}
else if (cmd === "call") {
    call().catch(exit);
}
else if (cmd === "config") {
    console.log(configText());
}
else if (cmd === "setup") {
    for (const line of installSkill({ force: process.argv.includes("--force") }))
        console.log(line);
}
else if (cmd === "addin-manifest") {
    console.log(addinManifestText());
}
else {
    serve();
}
