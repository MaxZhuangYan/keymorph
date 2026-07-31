import { describe, test } from "node:test";
import assert from "node:assert/strict";
import { execFile } from "node:child_process";
import { chmod, mkdir, mkdtemp, readFile, stat, writeFile } from "node:fs/promises";
import { tmpdir } from "node:os";
import path from "node:path";
import { promisify } from "node:util";

import { createDemoDeck } from "../../src/demo/createDemoDeck.ts";
import { validateIR } from "../../src/ir/index.ts";
import { exportIrToPptx, parsePptxToIr } from "../../src/pptx/index.ts";
import { encodePng, type RgbaImage } from "../../src/report/fidelity.ts";
import {
  createProductApiResponse,
  createProductBundle,
  benchmarkKeynoteDeck,
  createProductFrameFidelityInsights,
  exportProductBundleBaseline,
  exportProductBundleKeynote,
  inspectProductInput,
  refreshProductBundleQa,
  type ProductBundleManifest
} from "../../src/cli.ts";

const execFileAsync = promisify(execFile);

describe("product bundle workflow", () => {
  test("creates the concrete local bundle artifacts from IR input", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-bundle-"));
    const inputPath = path.join(dir, "source.ir.json");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, `${JSON.stringify(createDemoDeck(), null, 2)}\n`, "utf8");

    const bundle = await createProductBundle(inputPath, bundleDir, { jobId: "fixture-job" });
    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;
    const deck = JSON.parse(await readFile(path.join(bundleDir, "deck.ir.json"), "utf8"));
    const report = JSON.parse(await readFile(path.join(bundleDir, "loss-report.json"), "utf8"));
    const productQa = JSON.parse(await readFile(path.join(bundleDir, "product-qa.json"), "utf8"));
    const videoPlan = JSON.parse(await readFile(path.join(bundleDir, "video-plan.json"), "utf8"));
    const videoStatus = JSON.parse(await readFile(path.join(bundleDir, "video-status.json"), "utf8"));

    assert.equal(bundle.jobId, "fixture-job");
    assert.equal(bundle.sourceKind, "ir");
    assert.equal(validateIR(deck).valid, true);
    assert.equal(manifest.artifacts.source, "source.ir.json");
    assert.equal(manifest.artifacts.deckIr, "deck.ir.json");
    assert.equal(manifest.artifacts.runtimeHtml, "runtime.html");
    assert.equal(manifest.artifacts.rebuiltPptx, "rebuilt.pptx");
    assert.equal(manifest.artifacts.productQa, "product-qa.json");
    assert.equal(manifest.artifacts.recommendedPptx, "rebuilt.pptx");
    assert.equal(manifest.artifacts.lossReport, "loss-report.json");
    assert.equal(manifest.artifacts.videoPlan, "video-plan.json");
    assert.equal(manifest.artifacts.videoStatus, "video-status.json");
    assert.equal(manifest.artifacts.baselineStatus, "baseline-status.json");
    assert.equal(manifest.artifacts.baselineFrameFidelity, null);
    assert.equal(manifest.slideCount, createDemoDeck().deck.slides.length);
    assert.equal(report.generatedAt.length > 0, true);
    assert.equal(productQa.recommendedPptx, "rebuilt.pptx");
    assert.equal(productQa.recommendedKind, "rebuilt-pptx");
    assert.equal(productQa.candidates.some((candidate: { artifact: string }) => candidate.artifact === "rebuilt.pptx"), true);
    assert.equal(videoPlan.frames.length, bundle.videoPlan.totalFrames);
    assert.deepEqual(videoStatus.dependencies.available, bundle.videoDependencies.available);
    assert.match(await readFile(path.join(bundleDir, "runtime.html"), "utf8"), /window\.__KEYMORPH_DECK__/);
    assert.ok((await stat(path.join(bundleDir, "rebuilt.pptx"))).size > 0);
  });

  test("builds the local API response from the same bundle manifest", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-api-"));
    const inputPath = path.join(dir, "source.ir.json");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, `${JSON.stringify(createDemoDeck(), null, 2)}\n`, "utf8");

    const bundle = await createProductBundle(inputPath, bundleDir, { jobId: "api-job" });
    const response = createProductApiResponse(bundle, "/demo/out/jobs/api-job") as {
      previewUrl: string;
      manifestUrl: string;
      runtimeMode: string;
      runtimeFidelity: string;
      baselineCanRun: boolean;
      downloads: Record<string, string | null>;
      recommendedPptx: string | null;
      videoEndpoint: string;
      baselineEndpoint: string;
      keynoteEndpoint: string;
    };

    assert.equal(response.previewUrl, "/demo/out/jobs/api-job/runtime.html");
    assert.equal(response.manifestUrl, "/demo/out/jobs/api-job/manifest.json");
    assert.equal(response.runtimeMode, "keymorph-ir");
    assert.equal(response.runtimeFidelity, "ir-reconstructed");
    assert.equal(response.baselineCanRun, false);
    assert.equal(response.downloads.source, "/demo/out/jobs/api-job/source.ir.json");
    assert.equal(response.recommendedPptx, "/demo/out/jobs/api-job/rebuilt.pptx");
    assert.equal(response.downloads.recommendedPptx, "/demo/out/jobs/api-job/rebuilt.pptx");
    assert.equal(response.downloads.productQa, "/demo/out/jobs/api-job/product-qa.json");
    assert.equal(response.downloads.videoPlan, "/demo/out/jobs/api-job/video-plan.json");
    assert.equal(response.downloads.videoStatus, "/demo/out/jobs/api-job/video-status.json");
    assert.equal(response.downloads.hybridPptx, null);
    assert.equal(response.downloads.staticStepsPptx, null);
    assert.equal(response.downloads.baselineStatus, "/demo/out/jobs/api-job/baseline-status.json");
    assert.equal(response.downloads.baselineFidelity, null);
    assert.equal(response.videoEndpoint, "/api/jobs/api-job/video");
    assert.equal(response.baselineEndpoint, "/api/jobs/api-job/baseline");
    assert.equal(response.keynoteEndpoint, "/api/jobs/api-job/keynote");
  });

  test("inspects input without launching Keynote automation", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-inspect-"));
    const inputPath = path.join(dir, "source.ir.json");
    await writeFile(inputPath, `${JSON.stringify(createDemoDeck(), null, 2)}\n`, "utf8");

    const result = await inspectProductInput(inputPath);

    assert.equal(result.sourceKind, "ir");
    assert.equal(result.validation.valid, true);
    assert.equal(result.slideCount, 2);
    assert.equal(result.videoPlan.totalFrames, 159);
  });

  test("reports on-demand Keynote export as unavailable without launching Keynote by default", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-keynote-"));
    const inputPath = path.join(dir, "source.ir.json");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, `${JSON.stringify(createDemoDeck(), null, 2)}\n`, "utf8");
    await createProductBundle(inputPath, bundleDir, { jobId: "keynote-job" });

    const result = await exportProductBundleKeynote(bundleDir);
    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;

    assert.equal(result.status, "dependency-missing");
    assert.match(result.message, /Keynote GUI automation is disabled by default|Keynote conversion requires macOS/);
    assert.equal(manifest.keynote.available, false);
  });

  test("refreshes product QA for an existing bundle", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-qa-refresh-"));
    const inputPath = path.join(dir, "source.ir.json");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, `${JSON.stringify(createDemoDeck(), null, 2)}\n`, "utf8");
    await createProductBundle(inputPath, bundleDir, { jobId: "qa-refresh-job" });

    const result = await refreshProductBundleQa(bundleDir);
    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;

    assert.equal(result.reportPath, path.join(bundleDir, "product-qa.json"));
    assert.equal(result.report.recommendedPptx, "rebuilt.pptx");
    assert.equal(manifest.artifacts.recommendedPptx, "rebuilt.pptx");
    assert.equal(manifest.productQa.recommendedPptx, "rebuilt.pptx");
  });

  test("uses Keynote movie export as the main runtime when automation is allowed", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-keynote-movie-"));
    const inputPath = path.join(dir, "source.key");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, "stub keynote package", "utf8");

    const redPoster = encodePng(image(4, 4, new Array(4 * 4).fill([255, 0, 0, 255]).flat()));
    const bluePoster = encodePng(image(4, 4, new Array(4 * 4).fill([0, 0, 255, 255]).flat()));

    const bundle = await createProductBundle(inputPath, bundleDir, {
      jobId: "keynote-movie-job",
      allowKeynoteAutomation: true,
      keynoteBridgeExport: async (_keynotePath, pptxPath) => {
        await exportIrToPptx(createDemoDeck(), pptxPath);
      },
      keynoteMovieExport: async (_keynotePath, moviePath) => {
        await writeFile(moviePath, "stub movie", "utf8");
      },
      keynoteBuildStageImageExport: async (_keynotePath, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        await writeFile(path.join(outputDir, "stage-001.png"), redPoster);
        await writeFile(path.join(outputDir, "stage-002.png"), bluePoster);
        await writeFile(path.join(outputDir, "stage-003.png"), redPoster);
      },
      segmentVideoSplit: async (inputMoviePath, segments, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        const commands = [];
        for (const segment of segments.slice(0, 2)) {
          const outputPath = path.join(outputDir, segment.outputName);
          await writeFile(outputPath, mp4Bytes());
          commands.push({
            tool: "ffmpeg" as const,
            command: "ffmpeg",
            args: [],
            inputPath: inputMoviePath,
            outputPath,
            segment
          });
        }
        return { commands };
      },
      keynoteHtmlExport: async (_keynotePath, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        await writeFile(path.join(outputDir, "index.html"), "<!doctype html><title>Keynote Native Runtime</title>", "utf8");
      }
    });

    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;

    assert.equal(bundle.sourceKind, "keynote");
    assert.equal(manifest.runtime.mode, "keynote-movie");
    assert.equal(manifest.runtime.fidelity, "keynote-rendered-video");
    assert.equal(manifest.artifacts.runtimeHtml, "runtime.html");
    assert.equal(manifest.artifacts.irRuntimeHtml, "runtime-ir.html");
    assert.equal(manifest.artifacts.keynoteHtml, null);
    assert.equal(manifest.artifacts.keynoteMovie, "keynote-movie.m4v");
    assert.equal(manifest.artifacts.renderVideo, "keynote-movie.m4v");
    assert.equal(manifest.artifacts.segmentPlan, "segment-plan.json");
    assert.equal(manifest.artifacts.segmentedPptx, "segmented.pptx");
    const runtimeHtml = await readFile(path.join(bundleDir, "runtime.html"), "utf8");
    assert.match(runtimeHtml, /<video src="keynote-movie\.m4v"/);
    assert.match(await readFile(path.join(bundleDir, "runtime-ir.html"), "utf8"), /window\.__KEYMORPH_DECK__/);
    assert.match(await readFile(path.join(bundleDir, "keynote-movie.m4v"), "utf8"), /stub movie/);
    assert.ok((await stat(path.join(bundleDir, "segment-plan.json"))).size > 0);
    assert.ok((await stat(path.join(bundleDir, "segmented.pptx"))).size > 0);
  });

  test("exposes segmented high-fidelity PPTX downloads for Keynote movie bundles", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-segmented-pptx-"));
    const inputPath = path.join(dir, "source.key");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, "stub keynote package", "utf8");

    const redPoster = encodePng(image(4, 4, new Array(4 * 4).fill([255, 0, 0, 255]).flat()));
    const bluePoster = encodePng(image(4, 4, new Array(4 * 4).fill([0, 0, 255, 255]).flat()));

    const bundle = await createProductBundle(inputPath, bundleDir, {
      jobId: "segmented-job",
      allowKeynoteAutomation: true,
      keynoteBridgeExport: async (_keynotePath, pptxPath) => {
        await exportIrToPptx(createDemoDeck(), pptxPath);
      },
      keynoteMovieExport: async (_keynotePath, moviePath) => {
        await writeFile(moviePath, "stub movie", "utf8");
      },
      segmentVideoSplit: async (inputMoviePath, segments, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        const commands = [];
        for (const segment of segments.slice(0, 2)) {
          const outputPath = path.join(outputDir, segment.outputName);
          await writeFile(outputPath, mp4Bytes());
          commands.push({
            tool: "ffmpeg" as const,
            command: "ffmpeg",
            args: [],
            inputPath: inputMoviePath,
            outputPath,
            segment
          });
        }
        return { commands };
      },
      segmentPosterCreate: async (_videoPath, _durationMs, outputDir, id) => {
        const startPosterPath = path.join(outputDir, `${id}-start.png`);
        const endPosterPath = path.join(outputDir, `${id}-end.png`);
        await writeFile(startPosterPath, redPoster);
        await writeFile(endPosterPath, bluePoster);
        return [startPosterPath, endPosterPath];
      }
    });

    const response = createProductApiResponse(bundle, "/demo/out/jobs/segmented-job") as { downloads: Record<string, string | null> };
    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;
    const productQa = JSON.parse(await readFile(path.join(bundleDir, "product-qa.json"), "utf8"));

    assert.equal(manifest.artifacts.segmentPlan, "segment-plan.json");
    assert.equal(manifest.artifacts.segmentedPptx, "segmented.pptx");
    assert.equal(manifest.artifacts.keynoteBuildStages, null);
    assert.equal(manifest.artifacts.staticStepsPptx, null);
    assert.equal(manifest.artifacts.hybridPptx, "hybrid.pptx");
    assert.equal(manifest.artifacts.productQa, "product-qa.json");
    assert.equal(manifest.artifacts.recommendedPptx, "hybrid.pptx");
    assert.equal(manifest.productQa.recommendedPptx, "hybrid.pptx");
    assert.equal(productQa.recommendedPptx, "hybrid.pptx");
    assert.equal(productQa.checks.buildStageImageCount, 0);
    assert.equal(productQa.checks.hasKeynoteBuildStages, false);
    assert.equal(productQa.checks.denseStaticFrameCount, 0);
    assert.equal(productQa.candidates.some((candidate: { artifact: string; mediaCount: number }) => candidate.artifact === "segmented.pptx" && candidate.mediaCount > 0), true);
    assert.equal(response.downloads.segmentedPptx, "/demo/out/jobs/segmented-job/segmented.pptx");
    assert.equal(response.downloads.hybridPptx, "/demo/out/jobs/segmented-job/hybrid.pptx");
    assert.equal(response.downloads.anchoredHybridPptx, null);
    assert.equal(response.downloads.recommendedPptx, "/demo/out/jobs/segmented-job/hybrid.pptx");
    assert.equal(response.downloads.productQa, "/demo/out/jobs/segmented-job/product-qa.json");
    assert.equal(response.downloads.staticStepsPptx, null);
    assert.ok((await stat(path.join(bundleDir, "segmented.pptx"))).size > 0);
    assert.ok((await stat(path.join(bundleDir, "hybrid.pptx"))).size > 0);
  });

  test("keeps hybrid PPTX v5-compatible with boundary stills around full videos", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-hybrid-v5-"));
    const inputPath = path.join(dir, "source.key");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, "stub keynote package", "utf8");

    const redPoster = encodePng(image(4, 4, new Array(4 * 4).fill([255, 0, 0, 255]).flat()));
    const bluePoster = encodePng(image(4, 4, new Array(4 * 4).fill([0, 0, 255, 255]).flat()));

    const bundle = await createProductBundle(inputPath, bundleDir, {
      jobId: "hybrid-v5-job",
      allowKeynoteAutomation: true,
      keynoteBridgeExport: async (_keynotePath, pptxPath) => {
        await exportIrToPptx(createDemoDeck(), pptxPath);
      },
      keynoteMovieExport: async (_keynotePath, moviePath) => {
        await writeFile(moviePath, "stub movie", "utf8");
      },
      segmentVideoSplit: async (inputMoviePath, segments, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        const segment = { ...segments[0], endMs: segments[0].startMs + 3000, durationMs: 3000 };
        const outputPath = path.join(outputDir, segment.outputName);
        await writeFile(outputPath, mp4Bytes());
        return {
          commands: [
            {
              tool: "ffmpeg" as const,
              command: "ffmpeg",
              args: [],
              inputPath: inputMoviePath,
              outputPath,
              segment
            }
          ]
        };
      },
      segmentPosterCreate: async (_videoPath, _durationMs, outputDir, id) => {
        const startPosterPath = path.join(outputDir, `${id}-start.png`);
        const endPosterPath = path.join(outputDir, `${id}-end.png`);
        await writeFile(startPosterPath, redPoster);
        await writeFile(endPosterPath, bluePoster);
        return [startPosterPath, endPosterPath];
      }
    });

    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;
    const hybrid = await parsePptxToIr(bundle.paths.hybridPptx);
    const videoSlides = hybrid.deck.slides.filter((slide) => slide.objects.some((object) => object.type === "media"));
    const holdSlides = hybrid.deck.slides.filter((slide) => slide.objects.some((object) => object.type === "image"));

    assert.equal(manifest.artifacts.hybridPptx, "hybrid.pptx");
    assert.equal(videoSlides.length, 1);
    assert.equal(holdSlides.length, 2);
    assert.equal(hybrid.deck.slides.length, 3);
  });

  test("uses Keynote all-stage images as hybrid hold-state boundaries", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-stage-images-"));
    const inputPath = path.join(dir, "source.key");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, "stub keynote package", "utf8");

    const redPoster = encodePng(image(4, 4, new Array(4 * 4).fill([255, 0, 0, 255]).flat()));
    const greenPoster = encodePng(image(4, 4, new Array(4 * 4).fill([0, 255, 0, 255]).flat()));
    const bluePoster = encodePng(image(4, 4, new Array(4 * 4).fill([0, 0, 255, 255]).flat()));

    const bundle = await createProductBundle(inputPath, bundleDir, {
      jobId: "stage-images-job",
      allowKeynoteAutomation: true,
      keynoteBridgeExport: async (_keynotePath, pptxPath) => {
        await exportIrToPptx(createDemoDeck(), pptxPath);
      },
      keynoteMovieExport: async (_keynotePath, moviePath) => {
        await writeFile(moviePath, "stub movie", "utf8");
      },
      keynoteBuildStageImageExport: async (_keynotePath, outputDir, options) => {
        await mkdir(outputDir, { recursive: true });
        assert.equal(options.width, 2560);
        assert.equal(options.height, 1440);
        await writeFile(path.join(outputDir, "stage-001.png"), redPoster);
        await writeFile(path.join(outputDir, "stage-002.png"), greenPoster);
        await writeFile(path.join(outputDir, "stage-003.png"), bluePoster);
      },
      segmentVideoSplit: async (inputMoviePath, segments, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        const commands = [];
        for (const segment of segments.slice(0, 2)) {
          const outputPath = path.join(outputDir, segment.outputName);
          await writeFile(outputPath, mp4Bytes());
          commands.push({
            tool: "ffmpeg" as const,
            command: "ffmpeg",
            args: [],
            inputPath: inputMoviePath,
            outputPath,
            segment
          });
        }
        return { commands };
      },
      segmentPosterCreate: async (_videoPath, _durationMs, outputDir, id) => {
        const posterPath = path.join(outputDir, `${id}-poster.png`);
        await writeFile(posterPath, redPoster);
        return posterPath;
      }
    });

    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;
    const hybrid = await parsePptxToIr(bundle.paths.hybridPptx);
    const videoSlides = hybrid.deck.slides.filter((slide) => slide.objects.some((object) => object.type === "media"));
    const holdSlides = hybrid.deck.slides.filter((slide) => slide.objects.some((object) => object.type === "image"));

    assert.equal(manifest.artifacts.keynoteBuildStages, "keynote-build-stages");
    assert.equal(manifest.artifacts.staticStepsPptx, "static-steps.pptx");
    assert.equal(manifest.productQa.checks.buildStageImageCount, 3);
    assert.equal(videoSlides.length, 2);
    assert.equal(holdSlides.length, 3);
    assert.equal(hybrid.deck.slides.length, 5);
    const staticStages = await parsePptxToIr(bundle.paths.staticStepsPptx);
    assert.equal(staticStages.deck.slides.length, 3);
  });

  test("creates an anchored hybrid PPTX when Keynote stage images match movie frames", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-anchored-hybrid-"));
    const inputPath = path.join(dir, "source.key");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, "stub keynote package", "utf8");

    const redPoster = encodePng(image(4, 4, new Array(4 * 4).fill([255, 0, 0, 255]).flat()));
    const greenPoster = encodePng(image(4, 4, new Array(4 * 4).fill([0, 255, 0, 255]).flat()));
    const bluePoster = encodePng(image(4, 4, new Array(4 * 4).fill([0, 0, 255, 255]).flat()));

    const bundle = await createProductBundle(inputPath, bundleDir, {
      jobId: "anchored-hybrid-job",
      allowKeynoteAutomation: true,
      stageAnchorFps: 10,
      stageAnchorPassThreshold: 0.999,
      keynoteBridgeExport: async (_keynotePath, pptxPath) => {
        await exportIrToPptx(createDemoDeck(), pptxPath);
      },
      keynoteMovieExport: async (_keynotePath, moviePath) => {
        await writeFile(moviePath, "stub movie", "utf8");
      },
      keynoteBuildStageImageExport: async (_keynotePath, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        await writeFile(path.join(outputDir, "stage-001.png"), redPoster);
        await writeFile(path.join(outputDir, "stage-002.png"), greenPoster);
        await writeFile(path.join(outputDir, "stage-003.png"), bluePoster);
      },
      stageAnchorFrameExport: async (_deck, _moviePath, framesDir) => {
        await mkdir(framesDir, { recursive: true });
        const paths = [
          path.join(framesDir, "frame-000000.png"),
          path.join(framesDir, "frame-000002.png"),
          path.join(framesDir, "frame-000003.png")
        ];
        await writeFile(paths[0]!, redPoster);
        await writeFile(paths[1]!, greenPoster);
        await writeFile(paths[2]!, bluePoster);
        return [
          { frame: 0, timeMs: 0, imagePath: paths[0]! },
          { frame: 2, timeMs: 200, imagePath: paths[1]! },
          { frame: 3, timeMs: 300, imagePath: paths[2]! }
        ];
      },
      segmentVideoSplit: async (inputMoviePath, segments, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        const commands = [];
        for (const segment of segments) {
          const outputPath = path.join(outputDir, segment.outputName);
          await writeFile(outputPath, mp4Bytes());
          commands.push({
            tool: "ffmpeg" as const,
            command: "ffmpeg",
            args: [],
            inputPath: inputMoviePath,
            outputPath,
            segment
          });
        }
        return { commands };
      },
      segmentPosterCreate: async (_videoPath, _durationMs, outputDir, id) => {
        const posterPath = path.join(outputDir, `${id}-poster.png`);
        await writeFile(posterPath, redPoster);
        return posterPath;
      }
    });

    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;
    const report = JSON.parse(await readFile(path.join(bundleDir, "stage-anchor-report.json"), "utf8"));
    const highFidelityClick = await parsePptxToIr(bundle.paths.highFidelityClickPptx);
    const anchored = await parsePptxToIr(bundle.paths.anchoredHybridPptx);
    const response = createProductApiResponse(bundle, "/demo/out/jobs/anchored-hybrid-job") as { downloads: Record<string, string | null>; recommendedPptx: string | null };

    assert.equal(manifest.artifacts.stageAnchorReport, "stage-anchor-report.json");
    assert.equal(manifest.artifacts.highFidelityClickPptx, "high-fidelity-click.pptx");
    assert.equal(manifest.artifacts.anchoredHybridPptx, "anchored-hybrid.pptx");
    assert.equal(manifest.artifacts.recommendedPptx, "high-fidelity-click.pptx");
    assert.equal(manifest.productQa.recommendedKind, "high-fidelity-click-pptx");
    assert.equal(manifest.productQa.checks.hasStageAnchorReport, true);
    assert.equal(manifest.productQa.checks.hasHighFidelityClickPptx, true);
    assert.equal(manifest.productQa.checks.hasAnchoredHybridPptx, true);
    assert.equal(report.status, "pass");
    assert.deepEqual(report.matches.map((match: { timeMs: number }) => match.timeMs), [0, 200, 300]);
    assert.equal(highFidelityClick.deck.slides.filter((slide) => slide.objects.some((object) => object.type === "media")).length, 2);
    assert.equal(highFidelityClick.deck.slides.filter((slide) => slide.objects.some((object) => object.type === "image")).length, 3);
    assert.equal(anchored.deck.slides.filter((slide) => slide.objects.some((object) => object.type === "media")).length, 2);
    assert.equal(anchored.deck.slides.filter((slide) => slide.objects.some((object) => object.type === "image")).length, 3);
    assert.equal(response.downloads.stageAnchorReport, "/demo/out/jobs/anchored-hybrid-job/stage-anchor-report.json");
    assert.equal(response.downloads.highFidelityClickPptx, "/demo/out/jobs/anchored-hybrid-job/high-fidelity-click.pptx");
    assert.equal(response.downloads.anchoredHybridPptx, "/demo/out/jobs/anchored-hybrid-job/anchored-hybrid.pptx");
    assert.equal(response.recommendedPptx, "/demo/out/jobs/anchored-hybrid-job/high-fidelity-click.pptx");
  });

  test("creates stage anchors through the per-frame fallback extractor when ffmpeg is unavailable", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-anchor-fallback-"));
    const inputPath = path.join(dir, "source.key");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, "stub keynote package", "utf8");

    const redPoster = encodePng(image(4, 4, new Array(4 * 4).fill([255, 0, 0, 255]).flat()));
    const greenPoster = encodePng(image(4, 4, new Array(4 * 4).fill([0, 255, 0, 255]).flat()));
    const bluePoster = encodePng(image(4, 4, new Array(4 * 4).fill([0, 0, 255, 255]).flat()));
    const movieBytes = concat([
      isoBmffBox("ftyp", new Uint8Array([109, 112, 52, 50, 0, 0, 0, 0, 109, 112, 52, 50])),
      isoBmffBox("moov", isoBmffBox("mvhd", isoMovieHeaderBytes({ timescale: 10, duration: 4 })))
    ]);
    const fallbackFrames: number[] = [];

    await createProductBundle(inputPath, bundleDir, {
      jobId: "anchor-fallback-job",
      allowKeynoteAutomation: true,
      stageAnchorFps: 10,
      stageAnchorPassThreshold: 0.999,
      video: { ffmpegPath: "keymorph-missing-ffmpeg" },
      keynoteBridgeExport: async (_keynotePath, pptxPath) => {
        await exportIrToPptx(createDemoDeck(), pptxPath);
      },
      keynoteMovieExport: async (_keynotePath, moviePath) => {
        await writeFile(moviePath, movieBytes);
      },
      keynoteBuildStageImageExport: async (_keynotePath, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        await writeFile(path.join(outputDir, "stage-001.png"), redPoster);
        await writeFile(path.join(outputDir, "stage-002.png"), greenPoster);
        await writeFile(path.join(outputDir, "stage-003.png"), bluePoster);
      },
      stageAnchorFrameExtractor: async (_moviePath, frame) => {
        fallbackFrames.push(frame.frame);
        if (frame.frame === 0) {
          await writeFile(frame.imagePath, redPoster);
          return frame.imagePath;
        }
        if (frame.frame === 1) {
          await writeFile(frame.imagePath, greenPoster);
          return frame.imagePath;
        }
        if (frame.frame === 2) {
          await writeFile(frame.imagePath, bluePoster);
          return frame.imagePath;
        }
        return undefined;
      },
      segmentVideoSplit: async (inputMoviePath, segments, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        const commands = [];
        for (const segment of segments) {
          const outputPath = path.join(outputDir, segment.outputName);
          await writeFile(outputPath, mp4Bytes());
          commands.push({ tool: "ffmpeg" as const, command: "ffmpeg", args: [], inputPath: inputMoviePath, outputPath, segment });
        }
        return { commands };
      }
    });

    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;
    const report = JSON.parse(await readFile(path.join(bundleDir, "stage-anchor-report.json"), "utf8"));

    assert.ok(fallbackFrames.length > 3);
    assert.deepEqual(fallbackFrames.slice(0, 3), [0, 1, 2]);
    assert.equal(manifest.artifacts.stageAnchorReport, "stage-anchor-report.json");
    assert.equal(manifest.artifacts.highFidelityClickPptx, "high-fidelity-click.pptx");
    assert.equal(manifest.artifacts.anchoredHybridPptx, "anchored-hybrid.pptx");
    assert.equal(manifest.productQa.recommendedKind, "high-fidelity-click-pptx");
    assert.deepEqual(report.matches.map((match: { frame: number }) => match.frame), [0, 1, 2]);
  });

  test("does not recommend legacy hybrid PPTX when stage-anchor matching fails", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-anchor-warning-"));
    const inputPath = path.join(dir, "source.key");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, "stub keynote package", "utf8");

    const redPoster = encodePng(image(4, 4, new Array(4 * 4).fill([255, 0, 0, 255]).flat()));
    const greenPoster = encodePng(image(4, 4, new Array(4 * 4).fill([0, 255, 0, 255]).flat()));
    const bluePoster = encodePng(image(4, 4, new Array(4 * 4).fill([0, 0, 255, 255]).flat()));

    const bundle = await createProductBundle(inputPath, bundleDir, {
      jobId: "anchor-warning-job",
      allowKeynoteAutomation: true,
      stageAnchorPassThreshold: 0.999,
      keynoteBridgeExport: async (_keynotePath, pptxPath) => {
        await exportIrToPptx(createDemoDeck(), pptxPath);
      },
      keynoteMovieExport: async (_keynotePath, moviePath) => {
        await writeFile(moviePath, "stub movie", "utf8");
      },
      keynoteBuildStageImageExport: async (_keynotePath, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        await writeFile(path.join(outputDir, "stage-001.png"), redPoster);
        await writeFile(path.join(outputDir, "stage-002.png"), greenPoster);
        await writeFile(path.join(outputDir, "stage-003.png"), bluePoster);
      },
      stageAnchorFrameExport: async (_deck, _moviePath, framesDir) => {
        await mkdir(framesDir, { recursive: true });
        const paths = [path.join(framesDir, "frame-000000.png"), path.join(framesDir, "frame-000001.png"), path.join(framesDir, "frame-000002.png")];
        await writeFile(paths[0]!, redPoster);
        await writeFile(paths[1]!, redPoster);
        await writeFile(paths[2]!, redPoster);
        return [
          { frame: 0, timeMs: 0, imagePath: paths[0]! },
          { frame: 1, timeMs: 100, imagePath: paths[1]! },
          { frame: 2, timeMs: 200, imagePath: paths[2]! }
        ];
      },
      segmentVideoSplit: async (inputMoviePath, segments, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        const commands = [];
        for (const segment of segments.slice(0, 2)) {
          const outputPath = path.join(outputDir, segment.outputName);
          await writeFile(outputPath, mp4Bytes());
          commands.push({ tool: "ffmpeg" as const, command: "ffmpeg", args: [], inputPath: inputMoviePath, outputPath, segment });
        }
        return { commands };
      }
    });

    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;
    const report = JSON.parse(await readFile(path.join(bundleDir, "stage-anchor-report.json"), "utf8"));

    assert.equal(report.status, "warning");
    assert.equal(manifest.artifacts.hybridPptx, "hybrid.pptx");
    assert.equal(manifest.artifacts.anchoredHybridPptx, null);
    assert.equal(manifest.artifacts.recommendedPptx, "segmented.pptx");
    assert.equal(manifest.productQa.recommendedKind, "segmented-pptx");
    assert.equal(bundle.manifest.artifacts.recommendedPptx, "segmented.pptx");
  });

  test("does not align Keynote all-stage images when boundary count mismatches video segments", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-stage-mismatch-"));
    const inputPath = path.join(dir, "source.key");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, "stub keynote package", "utf8");

    const redPoster = encodePng(image(4, 4, new Array(4 * 4).fill([255, 0, 0, 255]).flat()));
    const bluePoster = encodePng(image(4, 4, new Array(4 * 4).fill([0, 0, 255, 255]).flat()));

    const bundle = await createProductBundle(inputPath, bundleDir, {
      jobId: "stage-mismatch-job",
      allowKeynoteAutomation: true,
      keynoteBridgeExport: async (_keynotePath, pptxPath) => {
        await exportIrToPptx(createDemoDeck(), pptxPath);
      },
      keynoteMovieExport: async (_keynotePath, moviePath) => {
        await writeFile(moviePath, "stub movie", "utf8");
      },
      keynoteBuildStageImageExport: async (_keynotePath, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        await writeFile(path.join(outputDir, "stage-001.png"), redPoster);
        await writeFile(path.join(outputDir, "stage-002.png"), bluePoster);
      },
      segmentVideoSplit: async (inputMoviePath, segments, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        const commands = [];
        for (const segment of segments.slice(0, 2)) {
          const outputPath = path.join(outputDir, segment.outputName);
          await writeFile(outputPath, mp4Bytes());
          commands.push({
            tool: "ffmpeg" as const,
            command: "ffmpeg",
            args: [],
            inputPath: inputMoviePath,
            outputPath,
            segment
          });
        }
        return { commands };
      },
      segmentPosterCreate: async (_videoPath, _durationMs, outputDir, id) => {
        const startPosterPath = path.join(outputDir, `${id}-start.png`);
        const endPosterPath = path.join(outputDir, `${id}-end.png`);
        await writeFile(startPosterPath, redPoster);
        await writeFile(endPosterPath, bluePoster);
        return [startPosterPath, endPosterPath];
      }
    });

    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;
    assert.equal(manifest.productQa.status, "warning");
    assert.equal(manifest.artifacts.staticStepsPptx, "static-steps.pptx");
    assert.equal(manifest.artifacts.hybridPptx, null);
    assert.equal(manifest.artifacts.recommendedPptx, "segmented.pptx");
    assert.equal(manifest.productQa.checks.buildStageImageCount, 2);
    assert.match(manifest.productQa.message, /segmented\.pptx/);
    const staticStages = await parsePptxToIr(bundle.paths.staticStepsPptx);
    assert.equal(staticStages.deck.slides.length, 2);
  });

  test("materializes used native Keynote package images into bundle-local runtime assets", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-native-assets-"));
    const keyPath = path.join(dir, "native.key");
    const bundleDir = path.join(dir, "bundle");
    await mkdir(path.join(keyPath, "Data"), { recursive: true });
    await mkdir(path.join(keyPath, "Index"), { recursive: true });
    const largeImage = concat([pngBytes(1300, 1300), new Uint8Array(2 * 1024 * 1024 + 1)]);
    await writeFile(path.join(keyPath, "Data", "hero large.png"), largeImage);
    await writeFile(path.join(keyPath, "Index", "Slide-1.iwa"), concat([protoString("Data/hero large.png")]));

    await createProductBundle(keyPath, bundleDir, { jobId: "native-assets-job" });

    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;
    const deck = JSON.parse(await readFile(path.join(bundleDir, "deck.ir.json"), "utf8"));
    const runtimeHtml = await readFile(path.join(bundleDir, "runtime.html"), "utf8");
    const materializedAsset = deck.deck.assets.find((asset) => asset.name === "hero large.png");

    assert.equal(manifest.artifacts.nativeAssets, "assets/native");
    assert.match(materializedAsset.uri, /^assets\/native\/hero-large-[a-f0-9]{12}\.png$/);
    assert.equal(materializedAsset.metadata.nativeMaterializedAsset, true);
    assert.match(runtimeHtml, /assets\/native\/hero-large-[a-f0-9]{12}\.png/);
    assert.equal((await stat(path.join(bundleDir, materializedAsset.uri))).size, largeImage.byteLength);
    assert.equal(deck.conversion.messages.some((message) => message.code === "keynote-native-assets-materialized"), true);
  });

  test("materializes native Keynote background images into bundle-local runtime assets", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-native-background-"));
    const keyPath = path.join(dir, "native-background.key");
    const bundleDir = path.join(dir, "bundle");
    await mkdir(path.join(keyPath, "Data"), { recursive: true });
    await mkdir(path.join(keyPath, "Index"), { recursive: true });
    const backgroundBytes = concat([jpegBytes(1920, 1080), new Uint8Array(2 * 1024 * 1024 + 1)]);
    await writeFile(path.join(keyPath, "Data", "motionBackground-9012.jpeg"), backgroundBytes);
    await writeFile(path.join(keyPath, "Index", "Slide-1.iwa"), protoString("Background title"));

    await createProductBundle(keyPath, bundleDir, { jobId: "native-background-job" });

    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;
    const deck = JSON.parse(await readFile(path.join(bundleDir, "deck.ir.json"), "utf8"));
    const runtimeHtml = await readFile(path.join(bundleDir, "runtime.html"), "utf8");
    const backgroundAsset = deck.deck.assets.find((asset) => asset.name === "motionBackground-9012.jpeg");

    assert.equal(manifest.artifacts.nativeAssets, "assets/native");
    assert.equal(deck.deck.slides[0].background.type, "image");
    assert.match(backgroundAsset.uri, /^assets\/native\/motionBackground-9012-[a-f0-9]{12}\.jpeg$/);
    assert.equal(backgroundAsset.metadata.nativeMaterializedAsset, true);
    assert.match(runtimeHtml, /assets\/native\/motionBackground-9012-[a-f0-9]{12}\.jpeg/);
    assert.equal((await stat(path.join(bundleDir, backgroundAsset.uri))).size, backgroundBytes.byteLength);
  });

  test("preserves Keynote HTML separately without replacing the default IR runtime", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-keynote-html-"));
    const inputPath = path.join(dir, "source.key");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, "stub keynote package", "utf8");

    await createProductBundle(inputPath, bundleDir, {
      jobId: "keynote-html-job",
      allowKeynoteAutomation: true,
      keynoteBridgeExport: async (_keynotePath, pptxPath) => {
        await exportIrToPptx(createDemoDeck(), pptxPath);
      },
      keynoteMovieExport: async () => {
        throw new Error("Synthetic movie export failure");
      },
      keynoteHtmlExport: async (_keynotePath, outputDir) => {
        await mkdir(outputDir, { recursive: true });
        await writeFile(
          path.join(outputDir, "index.html"),
          "<!doctype html><title>Keynote Native Runtime</title><h1>KeyMorph Export Check</h1><p>Native Size AppleScript verification</p><p>作者和日期</p>",
          "utf8"
        );
      }
    });

    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;
    const runtimeHtml = await readFile(path.join(bundleDir, "runtime.html"), "utf8");

    assert.equal(manifest.runtime.mode, "keymorph-ir");
    assert.equal(manifest.artifacts.keynoteMovie, null);
    assert.equal(manifest.artifacts.keynoteHtml, "keynote-html/index.html");
    assert.match(runtimeHtml, /window\.__KEYMORPH_DECK__/);
    assert.doesNotMatch(runtimeHtml, /location\.replace\("keynote-html\/index\.html"\)/);
    assert.doesNotMatch(runtimeHtml, /KeyMorph Export Check/);
    assert.match(await readFile(path.join(bundleDir, "keynote-html", "index.html"), "utf8"), /Keynote Native Runtime/);
  });

  test("keeps movie runtime when exporter reports an error after writing a movie", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-keynote-movie-late-error-"));
    const inputPath = path.join(dir, "source.key");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, "stub keynote package", "utf8");

    await createProductBundle(inputPath, bundleDir, {
      jobId: "keynote-movie-late-error-job",
      allowKeynoteAutomation: true,
      keynoteBridgeExport: async (_keynotePath, pptxPath) => {
        await exportIrToPptx(createDemoDeck(), pptxPath);
      },
      keynoteMovieExport: async (_keynotePath, moviePath) => {
        await writeFile(moviePath, "movie completed before timeout", "utf8");
        throw new Error("Synthetic late AppleEvent timeout");
      },
      keynoteHtmlExport: async () => {
        throw new Error("HTML fallback should not run");
      }
    });

    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;
    assert.equal(manifest.runtime.mode, "keynote-movie");
    assert.equal(manifest.artifacts.keynoteMovie, "keynote-movie.m4v");
    assert.match(await readFile(path.join(bundleDir, "keynote-movie.m4v"), "utf8"), /movie completed/);
  });

  test("exports a Keynote golden baseline from the bundle copy and compares runtime frames", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-baseline-"));
    const inputPath = path.join(dir, "original-source.key");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, "stub keynote package", "utf8");

    await createProductBundle(inputPath, bundleDir, {
      jobId: "baseline-job",
      allowKeynoteAutomation: true,
      keynoteBridgeExport: async (_keynotePath, pptxPath) => {
        await exportIrToPptx(createDemoDeck(), pptxPath);
      },
      keynoteMovieExport: async (_keynotePath, moviePath) => {
        await writeFile(moviePath, "stub movie", "utf8");
      }
    });

    let keynoteFrameSource = "";
    const result = await exportProductBundleBaseline(bundleDir, {
      allowKeynoteAutomation: true,
      video: { fps: 1, scale: 1 },
      keynoteFrameExport: async (keynotePath, framesDir, plan) => {
        keynoteFrameSource = keynotePath;
        await mkdir(framesDir, { recursive: true });
        for (const frame of plan.frames) {
          await writeFile(path.join(framesDir, frame.outputPath), encodePng(image(1, 1, [255, 255, 255, 255])));
        }
      },
      runtimeFrameExport: async (_deck, framesDir, plan) => {
        await mkdir(framesDir, { recursive: true });
        for (const frame of plan.frames) {
          await writeFile(
            path.join(framesDir, frame.outputPath),
            encodePng(frame.frame === 1 ? image(1, 1, [0, 0, 0, 255]) : image(1, 1, [255, 255, 255, 255]))
          );
        }
      }
    });

    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;
    const status = JSON.parse(await readFile(path.join(bundleDir, "baseline-status.json"), "utf8"));
    const report = JSON.parse(await readFile(path.join(bundleDir, "baseline-fidelity.json"), "utf8"));

    assert.equal(result.status, "ready");
    assert.equal(keynoteFrameSource, path.join(bundleDir, "original-source.key"));
    assert.notEqual(keynoteFrameSource, inputPath);
    assert.equal(manifest.baseline.available, true);
    assert.equal(manifest.artifacts.baselineFrames, "frames/baseline");
    assert.equal(manifest.artifacts.baselineActualFrames, "frames/keymorph-baseline");
    assert.equal(manifest.artifacts.baselineFrameFidelity, "baseline-fidelity.json");
    assert.equal(manifest.artifacts.baselineFrameDiffs, "baseline-diffs");
    assert.equal(status.status, "ready");
    assert.equal(report.summary.mismatchedFrames, 1);
  });

  test("benchmarks a Keynote copy and ranks the lowest-fidelity frames", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-benchmark-"));
    const inputPath = path.join(dir, "source.key");
    const benchmarkDir = path.join(dir, "benchmark");
    await writeFile(inputPath, "stub keynote package", "utf8");

    const result = await benchmarkKeynoteDeck(inputPath, {
      outputDir: benchmarkDir,
      jobId: "benchmark-job",
      allowKeynoteAutomation: true,
      runBaseline: true,
      video: { fps: 1, scale: 1 },
      keynoteBridgeExport: async (_keynotePath, pptxPath) => {
        await exportIrToPptx(createDemoDeck(), pptxPath);
      },
      keynoteMovieExport: async (_keynotePath, moviePath) => {
        await writeFile(moviePath, "stub movie", "utf8");
      },
      baseline: {
        keynoteFrameExport: async (_keynotePath, framesDir, plan) => {
          await mkdir(framesDir, { recursive: true });
          for (const frame of plan.frames) {
            await writeFile(path.join(framesDir, frame.outputPath), encodePng(image(1, 1, [255, 255, 255, 255])));
          }
        },
        runtimeFrameExport: async (_deck, framesDir, plan) => {
          await mkdir(framesDir, { recursive: true });
          for (const frame of plan.frames) {
            await writeFile(
              path.join(framesDir, frame.outputPath),
              encodePng(frame.frame === 2 ? image(1, 1, [0, 0, 0, 255]) : image(1, 1, [255, 255, 255, 255]))
            );
          }
        }
      }
    });

    const summary = JSON.parse(await readFile(result.summaryPath, "utf8"));

    assert.equal(result.copiedSourcePath, path.join(benchmarkDir, "source-copy", "source.key"));
    assert.notEqual(result.copiedSourcePath, inputPath);
    assert.equal(summary.baseline.status, "ready");
    assert.equal(summary.baseline.worstFrames[0].frame, 2);
    assert.equal(summary.baseline.worstFrames[0].slideIndex, 0);
    assert.match(summary.baseline.worstFrames[0].diffPath, /baseline-diffs/);
    assert.equal(summary.baseline.worstSlides[0].slideIndex, 0);
    assert.ok(summary.nextRecommendedActions.some((action: string) => /worstFrames/.test(action)));
  });

  test("creates product fidelity insights for UI worst-frame triage", async () => {
    const report = {
      frames: [
        {
          frame: 0,
          timeMs: 0,
          referencePath: "/tmp/ref-0.png",
          actualPath: "/tmp/actual-0.png",
          outputPath: "frame-000000.png",
          resolution: { slideIndex: 0, slideId: "slide-a", slideTimeMs: 0, inTransition: false, transitionProgress: 0 },
          pixelFidelityScore: 0.98,
          mismatchRatio: 0.02,
          width: 1,
          height: 1,
          totalPixels: 1,
          comparedPixels: 1,
          mismatchedPixels: 0,
          missingPixels: 0,
          meanAbsoluteError: 0,
          rootMeanSquareError: 0,
          maxDelta: 0,
          threshold: 0.1,
          dimensionsMatch: true
        },
        {
          frame: 1,
          timeMs: 1000,
          referencePath: "/tmp/ref-1.png",
          actualPath: "/tmp/actual-1.png",
          outputPath: "frame-000001.png",
          resolution: { slideIndex: 1, slideId: "slide-b", slideTimeMs: 0, inTransition: false, transitionProgress: 0 },
          pixelFidelityScore: 0.42,
          mismatchRatio: 0.68,
          diffPath: "/tmp/diff-1.png",
          width: 1,
          height: 1,
          totalPixels: 1,
          comparedPixels: 1,
          mismatchedPixels: 1,
          missingPixels: 0,
          meanAbsoluteError: 1,
          rootMeanSquareError: 1,
          maxDelta: 1,
          threshold: 0.1,
          dimensionsMatch: true
        }
      ],
      summary: {
        bySlide: [
          { slideIndex: 0, slideId: "slide-a", frameCount: 1, transitionFrameCount: 0, totalPixels: 1, mismatchedPixels: 0, mismatchRatio: 0.02, meanPixelFidelityScore: 0.98, worstFrame: 0 },
          { slideIndex: 1, slideId: "slide-b", frameCount: 1, transitionFrameCount: 0, totalPixels: 1, mismatchedPixels: 1, mismatchRatio: 0.68, meanPixelFidelityScore: 0.42, worstFrame: 1 }
        ]
      }
    } as never;

    const insights = createProductFrameFidelityInsights(report, { frameLimit: 1, slideLimit: 1 });

    assert.equal(insights.worstFrames[0].frame, 1);
    assert.equal(insights.worstFrames[0].slideId, "slide-b");
    assert.equal(insights.worstSlides[0].slideIndex, 1);
  });

  test("CLI benchmark copies a Keynote source without running baseline by default", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-benchmark-cli-"));
    const inputPath = path.join(dir, "source.key");
    const benchmarkDir = path.join(dir, "benchmark");
    await mkdir(path.join(inputPath, "Index"), { recursive: true });
    await writeFile(path.join(inputPath, "Index", "Slide-1.iwa"), concat([protoString("Benchmark slide")]));

    const result = await execFileAsync(process.execPath, ["--experimental-transform-types", "src/cli.ts", "benchmark-key", inputPath, benchmarkDir], {
      cwd: path.resolve("."),
      timeout: 30000
    });
    const summary = JSON.parse(await readFile(path.join(benchmarkDir, "benchmark-summary.json"), "utf8"));

    assert.match(result.stdout, /Keynote benchmark generated:/);
    assert.equal(summary.copiedSourcePath, path.join(benchmarkDir, "source-copy", "source.key"));
    assert.notEqual(summary.copiedSourcePath, inputPath);
    assert.equal(summary.baseline.status, "not-run");
  });

  test("reports Keynote baseline as unsupported for non-Keynote bundles", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-baseline-unsupported-"));
    const inputPath = path.join(dir, "source.ir.json");
    const bundleDir = path.join(dir, "bundle");
    await writeFile(inputPath, `${JSON.stringify(createDemoDeck(), null, 2)}\n`, "utf8");
    await createProductBundle(inputPath, bundleDir, { jobId: "baseline-unsupported-job" });

    const result = await exportProductBundleBaseline(bundleDir, { video: { fps: 1, scale: 1 } });
    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;

    assert.equal(result.status, "unsupported");
    assert.match(result.message, /original \.key source/);
    assert.equal(manifest.baseline.available, false);
  });

  test("CLI convert writes the same bundle shape", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-cli-"));
    const inputPath = path.join(dir, "source.ir.json");
    const bundleDir = path.join(dir, "cli-bundle");
    await writeFile(inputPath, `${JSON.stringify(createDemoDeck(), null, 2)}\n`, "utf8");

    const result = await execFileAsync(process.execPath, ["--experimental-transform-types", "src/cli.ts", "convert", inputPath, bundleDir], {
      cwd: path.resolve("."),
      timeout: 30000
    });
    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;

    assert.match(result.stdout, /Bundle generated:/);
    assert.equal(manifest.sourceKind, "ir");
    assert.equal(manifest.artifacts.runtimeHtml, "runtime.html");
  });

  test("CLI convert auto-discovers a local ffmpeg-static binary", async () => {
    const dir = await mkdtemp(path.join(tmpdir(), "keymorph-product-cli-ffmpeg-"));
    const inputPath = path.join(dir, "source.ir.json");
    const bundleDir = path.join(dir, "cli-bundle");
    const ffmpegPath = path.join(dir, "node_modules", "ffmpeg-static", "ffmpeg");
    await mkdir(path.dirname(ffmpegPath), { recursive: true });
    await writeFile(ffmpegPath, "#!/bin/sh\nexit 0\n", "utf8");
    await chmod(ffmpegPath, 0o755);
    await writeFile(inputPath, `${JSON.stringify(createDemoDeck(), null, 2)}\n`, "utf8");

    await execFileAsync(process.execPath, ["--experimental-transform-types", path.resolve("src/cli.ts"), "convert", inputPath, bundleDir], {
      cwd: dir,
      timeout: 30000
    });
    const manifest = JSON.parse(await readFile(path.join(bundleDir, "manifest.json"), "utf8")) as ProductBundleManifest;

    assert.equal(manifest.video.dependencies.available.ffmpeg, true);
    assert.equal(manifest.video.dependencies.missing.includes("ffmpeg"), false);
  });

  test("dev UI includes Simplified and Traditional Chinese language options", async () => {
    const source = await readFile(path.resolve("scripts/dev.mjs"), "utf8");

    assert.match(source, /<option value="zh-Hans">简体中文<\/option>/);
    assert.match(source, /<option value="zh-Hant">繁體中文<\/option>/);
    assert.match(source, /把演示文稿拖到这里/);
    assert.match(source, /把簡報拖到這裡/);
    assert.match(source, /运行 Keynote 基准对比/);
    assert.match(source, /執行 Keynote 基準對比/);
    assert.match(source, /转换保真度/);
    assert.match(source, /轉換保真度/);
    assert.match(source, /Keynote 基准对比需要原始 \.key 源文件/);
    assert.match(source, /Keynote 基準對比需要原始 \.key 來源檔/);
    assert.match(source, /下载高清丝滑动画 PPTX/);
    assert.match(source, /下載高清流暢動畫 PPTX/);
    assert.match(source, /下载推荐 PPTX/);
    assert.match(source, /下載推薦 PPTX/);
    assert.match(source, /下载高清点击 PPTX/);
    assert.match(source, /下載高保真點擊 PPTX/);
    assert.match(source, /下载锚点动画\+定格 PPTX/);
    assert.match(source, /下載錨點動畫\+定格 PPTX/);
    assert.match(source, /下载动画\+定格混合 PPTX/);
    assert.match(source, /下載動畫\+定格混合 PPTX/);
    assert.match(source, /下载兜底静态步骤 PPTX/);
    assert.match(source, /下載備用靜態步驟 PPTX/);
    assert.match(source, /下载阶段锚点报告/);
    assert.match(source, /下載階段錨點報告/);
    assert.match(source, /downloadLink\(result\.downloads\.recommendedPptx, t\('downloadRecommendedPptx'\)\)/);
    assert.match(source, /downloadLink\(result\.downloads\.highFidelityClickPptx, t\('downloadHighFidelityClickPptx'\)\)/);
    assert.match(source, /downloadLink\(result\.downloads\.anchoredHybridPptx, t\('downloadAnchoredHybridPptx'\)\)/);
    assert.match(source, /downloadLink\(result\.downloads\.segmentedPptx, t\('downloadSegmentedPptx'\)\)/);
    assert.match(source, /downloadLink\(result\.downloads\.hybridPptx, t\('downloadHybridPptx'\)\)/);
    assert.match(source, /downloadLink\(result\.downloads\.staticStepsPptx, t\('downloadStaticStepsPptx'\)\)/);
    assert.match(source, /downloadLink\(result\.downloads\.stageAnchorReport, t\('downloadStageAnchorReport'\)\)/);
    assert.match(source, /pruneOldJobs\(jobId, 2\)/);
    assert.match(source, /baselineCanRun/);
    assert.match(source, /renderBaseline" type="button"' \+ \(baselineCanRun \? '' : ' disabled'\)/);
    assert.match(source, /keynoteEndpoint \+ '\?allowKeynote=1'/);
    assert.match(source, /downloadLink\(payload\.diffUrl, t\('openBaselineDiffs'\), true\)/);
    assert.match(source, /createProductFrameFidelityInsights/);
    assert.match(source, /worstFramesTitle/);
    assert.match(source, /最差帧/);
    assert.match(source, /最差影格/);
  });
});

function image(width: number, height: number, data: number[]): RgbaImage {
  return { width, height, data: new Uint8Array(data) };
}

function protoString(value: string, fieldNumber = 1): Uint8Array {
  const encoded = new TextEncoder().encode(value);
  return concat([varint((fieldNumber << 3) | 2), varint(encoded.length), encoded]);
}

function varint(value: number): Uint8Array {
  const bytes: number[] = [];
  let remaining = value;
  while (remaining > 0x7f) {
    bytes.push((remaining & 0x7f) | 0x80);
    remaining = Math.floor(remaining / 128);
  }
  bytes.push(remaining);
  return new Uint8Array(bytes);
}

function concat(chunks: Uint8Array[]): Uint8Array {
  const length = chunks.reduce((total, chunk) => total + chunk.byteLength, 0);
  const out = new Uint8Array(length);
  let offset = 0;
  for (const chunk of chunks) {
    out.set(chunk, offset);
    offset += chunk.byteLength;
  }
  return out;
}

function pngBytes(width = 1, height = 1): Uint8Array {
  const bytes = new Uint8Array([
    0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0x00, 0x00, 0x00, 0x0d, 0x49, 0x48, 0x44, 0x52,
    0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01, 0x08, 0x06, 0x00, 0x00, 0x00, 0x1f, 0x15, 0xc4,
    0x89, 0x00, 0x00, 0x00, 0x0a, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9c, 0x63, 0x00, 0x01, 0x00, 0x00,
    0x05, 0x00, 0x01, 0x0d, 0x0a, 0x2d, 0xb4, 0x00, 0x00, 0x00, 0x00, 0x49, 0x45, 0x4e, 0x44, 0xae,
    0x42, 0x60, 0x82
  ]);
  new DataView(bytes.buffer).setUint32(16, width, false);
  new DataView(bytes.buffer).setUint32(20, height, false);
  return bytes;
}

function mp4Bytes(): Uint8Array {
  return new Uint8Array([0, 0, 0, 24, 102, 116, 121, 112, 109, 112, 52, 50, 0, 0, 0, 0, 109, 112, 52, 50]);
}

function isoBmffBox(type: string, payload: Uint8Array): Uint8Array {
  const out = new Uint8Array(8 + payload.byteLength);
  const view = new DataView(out.buffer);
  view.setUint32(0, out.byteLength, false);
  out.set(new TextEncoder().encode(type).slice(0, 4), 4);
  out.set(payload, 8);
  return out;
}

function isoMovieHeaderBytes(input: { timescale: number; duration: number }): Uint8Array {
  const payload = new Uint8Array(100);
  const view = new DataView(payload.buffer);
  view.setUint8(0, 0);
  view.setUint32(12, input.timescale, false);
  view.setUint32(16, input.duration, false);
  return payload;
}

function jpegBytes(width: number, height: number): Uint8Array {
  return new Uint8Array([
    0xff,
    0xd8,
    0xff,
    0xc0,
    0x00,
    0x11,
    0x08,
    (height >> 8) & 0xff,
    height & 0xff,
    (width >> 8) & 0xff,
    width & 0xff,
    0x03,
    0x01,
    0x11,
    0x00,
    0x02,
    0x11,
    0x00,
    0x03,
    0x11,
    0x00,
    0xff,
    0xd9
  ]);
}
