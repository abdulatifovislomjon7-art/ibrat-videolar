// index.html dagi GSAP timeline'ni kadrma-kadr PNG qilib, ffmpeg bilan MP4 ga yig'adi.
import { createRequire } from "node:module";
const { chromium } = createRequire(import.meta.url)("playwright"); // oldindan o'rnatilgan Playwright
import { execFileSync } from "node:child_process";
import { mkdirSync, rmSync, existsSync, readFileSync } from "node:fs";
import path from "node:path";
import { fileURLToPath } from "node:url";

const dir = path.dirname(fileURLToPath(import.meta.url));
const FPS = 30;
const out = process.argv[2] || path.join(dir, "bilasizmi-video.mp4");
const frames = path.join(dir, "frames");
rmSync(frames, { recursive: true, force: true });
mkdirSync(frames);

const browser = await chromium.launch();
const page = await browser.newPage({ viewport: { width: 1080, height: 1920 }, deviceScaleFactor: 1 });
await page.goto("file://" + path.join(dir, "index.html") + "?render");
await page.evaluate(() => document.fonts.ready);
// timing.json bo'lsa (ovozli variant), vaqtlar undan olinadi
const timingPath = path.join(dir, "timing.json");
const timing = existsSync(timingPath) ? JSON.parse(readFileSync(timingPath, "utf8")) : null;
const duration = await page.evaluate((t) => window.buildTimeline(t), timing);
const total = Math.round(duration * FPS);

for (let i = 0; i < total; i++) {
  await page.evaluate((t) => { window.tl.seek(t, false); }, i / FPS);
  await page.screenshot({ path: path.join(frames, `f${String(i).padStart(4, "0")}.png`) });
}
await browser.close();

execFileSync("ffmpeg", [
  "-y", "-loglevel", "error", "-framerate", String(FPS),
  "-i", path.join(frames, "f%04d.png"),
  "-c:v", "libx264", "-pix_fmt", "yuv420p", "-crf", "18", "-preset", "medium",
  "-movflags", "+faststart", out,
]);
rmSync(frames, { recursive: true, force: true });
console.log(`Tayyor: ${out} (${total} kadr, ${duration}s)`);
