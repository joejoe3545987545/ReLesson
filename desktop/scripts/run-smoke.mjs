// 跑 npm run smoke，失败时把日志尾部用 ::error:: 注解抛出来。
// GitHub Actions 的步骤日志在仓库公开后仍需登录才能下载，注解（annotations）却是匿名可读的，
// 这样 CI 失败时不用登录也能看到关键报错。
import { spawnSync } from "node:child_process";

const py = process.env.RE_LESSON_PYTHON;
if (py) {
  const probe = spawnSync(py, ["-c", "import sys, openpyxl; print(sys.version.split()[0], openpyxl.__file__)"], {
    encoding: "utf8",
  });
  const out = (probe.stdout || "").trim();
  const err = (probe.stderr || "").trim().split("\n")[0] || "";
  console.log(`[smoke] RE_LESSON_PYTHON=${py} rc=${probe.status} ${out} ${err}`);
}

const result = spawnSync("npm run smoke", {
  encoding: "utf8",
  shell: true,
  env: process.env,
});
const output = `${result.stdout || ""}${result.stderr || ""}`;
process.stdout.write(output);

const status = result.status ?? 1;
if (status !== 0) {
  const tail = output
    .split(/\r?\n/)
    .filter((line) => line.trim().length > 0)
    .slice(-80)
    .join(" | ")
    .replace(/%/g, "%25");
  console.log(`::error title=smoke-failed::${tail.slice(0, 6000)}`);
  process.exit(status);
}
