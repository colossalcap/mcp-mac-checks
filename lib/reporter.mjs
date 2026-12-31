// Prints each check, and on GitHub adds a table to the run's page and a note for each failure.
import { appendFileSync } from "node:fs";
import { release } from "node:os";

const escape = (text) => text.replaceAll("%", "%25").replaceAll("\r", "").replaceAll("\n", "%0A");
const reason = (error) => String(error?.cause?.message ?? error?.message ?? error);

export default async function* reporter(events) {
  const where = `${process.env.CHECK_NAME ?? process.platform}, Node ${process.versions.node}, ${process.arch}, kernel ${release()}`;
  const rows = [];
  const notes = [];
  for await (const { type, data } of events) {
    if (type === "test:diagnostic" && data.message.startsWith("NOTE ")) {
      notes.push(data.message.slice(5));
      yield `      note: ${data.message.slice(5)}\n`;
    }
    if (type === "test:stderr" || type === "test:stdout") yield data.message;
    if (type !== "test:pass" && type !== "test:fail") continue;
    if (data.details?.type === "suite") continue;
    const skipped = data.skip !== undefined;
    const mark = type === "test:fail" ? "FAIL" : skipped ? "skip" : "pass";
    const why = type === "test:fail" ? reason(data.details.error) : skipped ? String(data.skip) : "";
    rows.push({ mark, name: data.name, why });
    yield `${mark}  ${data.name} (${Math.round(data.details.duration_ms)} ms)${why ? `\n      ${why.replaceAll("\n", "\n      ")}` : ""}\n`;
  }
  const count = (mark) => rows.filter((row) => row.mark === mark).length;
  const total = `${count("pass")} passed, ${count("FAIL")} failed, ${count("skip")} skipped`;
  yield `\n${where}: ${total}\n`;
  if (!process.env.GITHUB_ACTIONS) return;
  for (const row of rows.filter((row) => row.mark === "FAIL")) yield `::error title=${escape(row.name).replaceAll(":", "%3A").replaceAll(",", "%2C")}::${escape(row.why.slice(0, 1500))}\n`;
  const skipped = rows.filter((row) => row.mark === "skip").map((row) => `skipped: ${row.name} (${row.why})`);
  yield `::notice title=Result::${escape([`${where}: ${total}`, ...skipped, ...notes.map((note) => `note: ${note}`)].join("\n").slice(0, 6000))}\n`;
  const cell = (text) => text.replaceAll("|", "\\|").replaceAll("\n", " ").slice(0, 400);
  const table = rows.map((row) => `| ${row.mark} | ${cell(row.name)} | ${cell(row.why)} |`);
  appendFileSync(process.env.GITHUB_STEP_SUMMARY, [`### ${where}`, "", total, "", "| | Check | Detail |", "|---|---|---|", ...table, "", ...notes.map((note) => `- ${note}`), ""].join("\n"));
}
