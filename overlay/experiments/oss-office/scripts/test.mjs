import { readdir } from "node:fs/promises";
import { join } from "node:path";
import { spawn } from "node:child_process";

async function testsUnder(path) {
  const result = [];
  for (const entry of await readdir(path, { withFileTypes: true })) {
    const child = join(path, entry.name);
    if (entry.isDirectory()) result.push(...await testsUnder(child));
    else if (entry.name.endsWith(".test.ts")) result.push(child);
  }
  return result;
}
const files = [...await testsUnder("src"), ...await testsUnder("test")].sort();
if (!files.length) throw new Error("No prototype tests were found.");
const child = spawn(process.execPath, ["--import", "tsx", "--test", "--test-concurrency=1", ...files], { stdio: "inherit" });
child.on("exit", (code, signal) => { process.exitCode = signal ? 1 : code ?? 1; });
