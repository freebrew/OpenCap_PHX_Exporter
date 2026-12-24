import { spawnSync } from "node:child_process";
import { fileURLToPath } from "node:url";

const shell = process.platform === "win32" ? "powershell.exe" : "pwsh";
const script = fileURLToPath(new URL("./install.test.ps1", import.meta.url));
const result = spawnSync(shell, ["-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script], { stdio: "inherit" });
if (result.error) throw result.error;
process.exitCode = result.status ?? 1;
