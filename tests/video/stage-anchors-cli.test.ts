import { describe, test } from "node:test";
import assert from "node:assert/strict";
import { execFile } from "node:child_process";
import { mkdir, mkdtemp, readFile, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { promisify } from "node:util";

import { encodePng, type RgbaImage } from "../../src/report/fidelity.ts";

const execFileAsync = promisify(execFile);

describe("CLI stage-anchors", () => {
  test("writes a stable JSON report from sorted stage and frame PNG dirs", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-stage-anchors-cli-"));
    const stageDir = path.join(dir, "stages");
    const frameDir = path.join(dir, "frames");
    const reportPath = path.join(dir, "stage-anchor-report.json");
    await mkdir(stageDir, { recursive: true });
    await mkdir(frameDir, { recursive: true });

    await writeFile(path.join(stageDir, "stage-002.png"), solidPng([0, 255, 0, 255]));
    await writeFile(path.join(stageDir, "stage-001.png"), solidPng([255, 0, 0, 255]));
    await writeFile(path.join(stageDir, "stage-003.png"), solidPng([0, 0, 255, 255]));
    await writeFile(path.join(frameDir, "frame-000003.png"), solidPng([0, 0, 255, 255]));
    await writeFile(path.join(frameDir, "frame-000002.png"), solidPng([0, 255, 0, 255]));
    await writeFile(path.join(frameDir, "frame-000000.png"), solidPng([255, 0, 0, 255]));

    const result = await execFileAsync(
      process.execPath,
      [
        "--experimental-transform-types",
        "src/cli.ts",
        "stage-anchors",
        stageDir,
        frameDir,
        reportPath,
        "--fps",
        "10",
        "--threshold",
        "0.999",
        "--sample-width",
        "2",
        "--sample-height",
        "2"
      ],
      { cwd: path.resolve("."), timeout: 30000 }
    );
    const report = JSON.parse(await readFile(reportPath, "utf8"));
    const stdoutReport = JSON.parse(result.stdout);

    assert.equal(report.status, "pass");
    assert.equal(stdoutReport.status, "pass");
    assert.equal(report.stageCount, 3);
    assert.equal(report.frameCount, 3);
    assert.equal(report.matchedCount, 3);
    assert.equal(report.confidentCount, 3);
    assert.equal(report.monotonic, true);
    assert.equal(report.passThreshold, 0.999);
    assert.deepEqual(report.matches.map((match: { frame: number }) => match.frame), [0, 2, 3]);
    assert.deepEqual(report.matches.map((match: { timeMs: number }) => match.timeMs), [0, 200, 300]);
  });

  test("returns warning for low-confidence matches and usage errors for missing args", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-stage-anchors-warning-"));
    const stageDir = path.join(dir, "stages");
    const frameDir = path.join(dir, "frames");
    const reportPath = path.join(dir, "stage-anchor-report.json");
    await mkdir(stageDir, { recursive: true });
    await mkdir(frameDir, { recursive: true });
    await writeFile(path.join(stageDir, "stage-001.png"), solidPng([255, 0, 0, 255]));
    await writeFile(path.join(frameDir, "frame-000000.png"), solidPng([0, 0, 255, 255]));

    await execFileAsync(
      process.execPath,
      ["--experimental-transform-types", "src/cli.ts", "stage-anchors", stageDir, frameDir, reportPath, "--threshold", "1"],
      { cwd: path.resolve("."), timeout: 30000 }
    );
    const report = JSON.parse(await readFile(reportPath, "utf8"));
    assert.equal(report.status, "warning");
    assert.equal(report.confidentCount, 0);

    await assert.rejects(
      execFileAsync(process.execPath, ["--experimental-transform-types", "src/cli.ts", "stage-anchors", stageDir], {
        cwd: path.resolve("."),
        timeout: 30000
      }),
      /Usage: stage-anchors/
    );
  });
});

function solidPng(color: number[]): Uint8Array {
  return encodePng(image(4, 4, new Array(4 * 4).fill(color).flat()));
}

function image(width: number, height: number, data: number[]): RgbaImage {
  return { width, height, data: new Uint8Array(data) };
}
