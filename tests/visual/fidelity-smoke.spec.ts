import path from "node:path";
import { readFile } from "node:fs/promises";
import { parseDocx } from "@extend-ai/react-docx-ooxml-core";
import { fileURLToPath } from "node:url";

import { expect, test, type Locator } from "@playwright/test";

import { startMockLlmServer } from "../../apps/playground/scripts/mock-llm-server.mjs";
import { createZip } from "../unit/helpers/zip";

const OPEN_DOCUMENT_FIXTURES = path.resolve(
  path.dirname(fileURLToPath(import.meta.url)),
  "../fixtures/opendocument"
);

const CONTENT_TYPES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>`;

const ROOT_RELATIONSHIPS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>`;

const DOCUMENT_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    <w:p><w:r><w:t>Fidelity smoke page one</w:t></w:r></w:p>
    <w:p><w:r><w:br w:type="page"/></w:r></w:p>
    <w:p><w:r><w:t>Fidelity smoke page two</w:t></w:r></w:p>
    <w:sectPr>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;

function smokeDocx(documentXml = DOCUMENT_XML): Buffer {
  return Buffer.from(
    createZip([
      { name: "[Content_Types].xml", content: CONTENT_TYPES_XML },
      { name: "_rels/.rels", content: ROOT_RELATIONSHIPS_XML },
      { name: "word/document.xml", content: documentXml },
    ])
  );
}

test("changes playground skins without losing the editor, agent draft or zoom controls", async ({ page }) => {
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "skins.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: smokeDocx(),
  });
  const paragraph = page.locator("[data-docx-paragraph-host]").filter({ hasText: "Fidelity smoke page one" }).first();
  await expect(paragraph).toBeVisible();
  await page.getByRole("button", { name: "Open agent", exact: true }).click();
  const composer = page.getByRole("textbox", { name: "Message the assistant" });
  await composer.fill("Keep this draft");
  const slider = page.getByRole("slider", { name: "Zoom level" });
  const track = page.locator('footer [data-slot="slider-track"]');
  const readOnly = page.getByRole("switch", { name: /read only/i });
  const picker = page.getByRole("button", { name: /^Theme,/ });
  const canvasBackground = () => page.locator("main > .bg-canvas").evaluate((element) => {
    const style = getComputedStyle(element);
    return [style.backgroundColor, style.backgroundImage];
  });
  const neutral = await canvasBackground();
  let edits = "";
  for (const [skin, label] of [
    ["glass", "Liquid Glass"], ["aqua", "Aqua"], ["terminal", "Terminal"],
    ["win98", "Windows 98"], ["material", "Material You"], ["default", "Default"],
  ]) {
    await picker.click();
    await page.getByRole("menuitemradio", { name: label, exact: true }).click();
    await expect(page.locator("html")).toHaveAttribute("data-skin", skin);
    if (skin === "glass" || skin === "aqua") expect(await canvasBackground()).toEqual(neutral);
    await expect(composer).toHaveValue("Keep this draft");
    await expect(readOnly).not.toBeChecked();
    await expect(page.locator("[data-clippy-sprite]")).toHaveCount(skin === "default" ? 1 : 0);
    if (skin !== "default") {
      await expect(page.locator(`[data-agent-symbol="${skin}"]`)).toHaveCount(3);
    }
    expect((await track.boundingBox())!.width).toBeGreaterThanOrEqual(150);
    await expect(slider).toHaveAttribute("aria-valuenow", "100");
    await paragraph.click();
    await page.keyboard.press("Home");
    await page.keyboard.type("x");
    edits += "x";
    await expect(paragraph).toContainText(edits + "Fidelity smoke page one");
  }
  await slider.press("ArrowRight");
  await expect(slider).toHaveAttribute("aria-valuenow", "101");
  await page.setViewportSize({ width: 390, height: 844 });
  expect((await track.boundingBox())!.width).toBeGreaterThanOrEqual(100);
  await expect(page.getByRole("combobox", { name: "Zoom", exact: true })).toBeInViewport();
});

test("keeps glass popups inside the viewport and respects the motion preference", async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.emulateMedia({ reducedMotion: "no-preference" });
  await page.goto("/?skin=glass");
  const orb = page.locator('header + [data-slot="tabs"] [data-agent-symbol="glass"] canvas');
  const frame = () => orb.evaluate((canvas: HTMLCanvasElement) => canvas.toDataURL());
  const initial = await frame();
  await expect.poll(async () => (await frame()) !== initial).toBe(true);
  const picker = page.getByRole("button", { name: /^Theme,/ });
  await expect(picker).toHaveAttribute("data-glass-host", "");
  await expect(page.getByRole("link", { name: "Vanilla JS" })).toHaveCSS("font-size", "0px");
  const overflow = () => page.evaluate(() => {
    const root = document.documentElement;
    return [root.scrollWidth - root.clientWidth, root.scrollHeight - root.clientHeight];
  });
  for (const trigger of [picker, page.getByRole("combobox", { name: "Zoom", exact: true })]) {
    await trigger.click();
    const popup = page.locator("[data-glass-popup][data-open]");
    await expect(popup).toBeVisible();
    await expect(popup.locator("..")).toHaveCSS("position", "fixed");
    expect(await overflow()).toEqual([0, 0]);
    await page.mouse.click(40, 570);
    await expect(page.locator("[data-glass-popup]:visible")).toHaveCount(0);
    expect(await overflow()).toEqual([0, 0]);
  }
  await page.emulateMedia({ reducedMotion: "reduce" });
  await page.evaluate(() => new Promise<void>(resolve => requestAnimationFrame(() => requestAnimationFrame(() => resolve()))));
  const still = await frame();
  await picker.click();
  await expect(page.getByRole("menuitemradio")).toHaveCount(6);
  await page.keyboard.press("Escape");
  await expect(picker).toHaveAttribute("aria-expanded", "false");
  expect((await frame()) === still).toBe(true);
});

test("keeps the full editor layout and applies glass menu choices to selected text", async ({ page }) => {
  await page.emulateMedia({ reducedMotion: "no-preference" });
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "selection.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: smokeDocx(),
  });
  const paragraph = page.locator('[data-docx-paragraph-node-index="0"]').first();
  await expect(paragraph).toContainText("Fidelity smoke page one");
  await page.getByRole("button", { name: "Open agent", exact: true }).click();
  const layout = () => page.locator("header, main, aside[aria-label=Assistant], footer").evaluateAll(
    (elements) => elements.map((el) => {
      const { x, y, width, height } = el.getBoundingClientRect();
      return [x, y, width, height];
    }),
  );
  const normal = await layout();
  const picker = page.getByRole("button", { name: /^Theme,/ });
  await picker.click();
  await expect(page.locator('[data-theme-menu] [role^="menuitem"]')).toHaveCount(6);
  await page.getByRole("menuitemradio", { name: "Liquid Glass" }).click();
  await expect(picker).toHaveAttribute("data-glass-host", "");
  await expect.poll(layout).toEqual(normal);
  await picker.click();
  const menu = page.locator('[data-theme-menu][data-glass-popup="grow"]');
  await expect(menu.locator(":scope > canvas")).toBeAttached();
  await expect(menu.getByRole("menuitemradio")).toHaveCount(6);
  await page.keyboard.press("Escape");
  await expect(menu).toBeHidden();

  await selectTextOffsets(paragraph, 0, 8);
  await expect.poll(() => page.evaluate(() => window.getSelection()?.toString())).toBe("Fidelity");
  await page.locator('button[aria-label="Font"]').click();
  const list = page.locator('[data-glass-popup="stretch"][data-open]');
  await expect(list.locator(":scope > canvas")).toBeAttached();
  await list.getByRole("option", { name: "Arial", exact: true }).click();
  await expect(list).toBeHidden();
  const font = (start: number, end: number) => page.evaluate(({ start, end }) => {
    const location = { kind: "paragraph", nodeIndex: 0 };
    return (window as any).__DOCX_TEST_HOOKS__.getRangeState({
      start: { location, offset: start }, end: { location, offset: end },
    }).styles[0].fontFamily;
  }, { start, end });
  await expect.poll(() => font(0, 8)).toBe("Arial");
  expect(await font(9, 14)).not.toBe("Arial");
});

test("glass leaves switches, popup choices, keyboard zoom and live edit review interactive", async ({ page }) => {
  const server = await startMockLlmServer({ chunkDelayMs: 25 });
  try {
    await page.addInitScript(url => {
      localStorage.setItem("react-docx-playground.agent.settings", JSON.stringify({
        harness: "ai-sdk", provider: "openai", openaiApi: "responses", baseURLs: { openai: url + "/v1" },
      }));
    }, server.url);
    await page.goto("/?skin=glass");
    await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
      name: "review.docx",
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: smokeDocx(),
    });
    await expect(page.locator("[data-docx-paragraph-host]").first()).toContainText("Fidelity smoke page one");
    const readOnly = page.getByRole("switch", { name: /read only/i });
    await expect(readOnly.locator("canvas[data-glass-control=switch]")).toBeAttached();
    await readOnly.click();
    await expect(readOnly).toBeChecked();
    await readOnly.press("Space");
    await expect(readOnly).not.toBeChecked();
    const slider = page.getByRole("slider", { name: "Zoom level" });
    await slider.press("ArrowRight");
    await expect(slider).toHaveAttribute("aria-valuenow", "101");
    await slider.press("ArrowLeft");
    await page.locator('button[aria-label="Font"]').click();
    await expect(page.locator('[data-slot="select-popup"][data-glass-popup="stretch"] > canvas')).toBeAttached();
    await page.keyboard.press("Escape");
    await page.getByRole("button", { name: "Open agent", exact: true }).click();
    await page.getByRole("button", { name: "Propose edits", exact: true }).click();
    await page.getByRole("textbox", { name: "Message the assistant" })
      .fill('replace "page one" with "first page" and replace "page two" with "second page"');
    await page.getByRole("button", { name: "Send", exact: true }).click();
    const review = page.getByRole("region", { name: "Proposed edits" });
    await expect(review).toBeVisible({ timeout: 15000 });
    await expect(review).toHaveCSS("overflow", "visible");
    await expect(page.locator("[data-clippy-sprite]")).toHaveCount(0);
    const second = review.getByRole("checkbox").nth(1);
    await expect(second.locator("canvas[data-glass-control=checkbox]")).toBeAttached();
    await second.click();
    await expect(second).not.toBeChecked();
    await page.getByRole("button", { name: /^Theme,/ }).click();
    await page.getByRole("menuitemradio", { name: "Material You" }).click();
    await expect(second).not.toBeChecked();
    await review.getByRole("button", { name: /Accept/ }).click();
    await expect(review).toHaveCount(0);
    await expect(page.locator("[data-docx-paragraph-host]").first()).toContainText("Fidelity smoke first page");
    await expect(page.locator("[data-docx-paragraph-host]").filter({ hasText: "Fidelity smoke page two" }).first()).toBeVisible();
  } finally {
    await server.close();
  }
});

test("clears visible highlights in tracked agent edits and restores them on undo", async ({ page }) => {
  const server = await startMockLlmServer({ chunkDelayMs: 0 });
  try {
    await page.addInitScript(url => {
      localStorage.setItem("react-docx-playground.agent.settings", JSON.stringify({
        harness: "google-adk", provider: "google", trackChanges: true, baseURLs: { google: url + "/v1beta" },
      }));
    }, server.url);
    const body = ["Title", "Body"].map(label =>
      `<w:p><w:r><w:t>${label}</w:t></w:r><w:r><w:rPr><w:highlight w:val="yellow"/></w:rPr><w:t>marked</w:t></w:r></w:p>`
    ).join("");
    await page.goto("/?skin=glass");
    await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
      name: "review.docx",
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: smokeDocx(DOCUMENT_XML.replace(/<w:p>[\s\S]*?<w:sectPr>/, body + "<w:sectPr>")),
    });
    const marks = page.locator("[data-docx-paragraph-host]").getByText("marked", { exact: true });
    const colors = () => marks.evaluateAll(runs => runs.map(run => getComputedStyle(run).backgroundColor));
    const yellow = ["rgb(255, 245, 157)", "rgb(255, 245, 157)"];
    await expect.poll(colors).toEqual(yellow);
    await page.getByRole("button", { name: "Open agent" }).click();
    await page.getByRole("textbox", { name: "Message the assistant" })
      .fill('clear highlights in "Title" and clear highlights in "Body"');
    await page.getByRole("button", { name: "Send", exact: true }).click();
    const changes = page.locator('[data-slot="changes-card"]');
    await expect(changes).toContainText("2 changes in the document");
    await expect(changes).toHaveCSS("overflow", "visible");
    await expect.poll(colors).toEqual(["rgba(0, 0, 0, 0)", "rgba(0, 0, 0, 0)"]);
    await changes.getByRole("button", { name: "Undo" }).click();
    await expect.poll(colors).toEqual(yellow);
  } finally {
    await server.close();
  }
});

test("keeps glass switches within the assistant settings at phone width", async ({ page }) => {
  await page.setViewportSize({ width: 390, height: 844 });
  await page.goto("/?skin=glass");
  await page.getByRole("button", { name: "Open agent", exact: true }).click();
  const assistant = page.getByRole("complementary", { name: "Assistant" });
  await assistant.getByRole("button", { name: "Settings", exact: true }).click();
  await expect(assistant.getByRole("heading", { name: "Assistant settings" })).toBeVisible();
  const control = assistant.getByRole("switch", { name: /Track direct edits/ });
  await expect(control.locator("canvas[data-glass-control=switch]")).toBeAttached();
  await control.scrollIntoViewIfNeeded();
  const viewport = assistant.locator(".overflow-y-auto");
  await expect.poll(() => viewport.evaluate(el => el.scrollWidth - el.clientWidth)).toBe(0);
});

test("keeps an agent key across panel toggles and forgets it on reload", async ({ page }) => {
  await page.addInitScript(() => {
    const key = "react-docx-playground.agent.key.anthropic";
    localStorage.setItem(key, "previous-local-key");
    sessionStorage.setItem(key, "previous-session-key");
  });
  await page.goto("/");
  const openSettings = async () => {
    await page.getByRole("button", { name: "Open agent" }).click();
    await page.getByRole("button", { name: "Settings", exact: true }).click();
  };
  const keyInput = page.getByLabel("Anthropic API key", { exact: true });
  await openSettings();
  await expect(keyInput).toHaveValue("");
  await expect(page.getByRole("switch", { name: /remember/i })).toHaveCount(0);
  await keyInput.fill("temporary-playground-key");
  await page.getByRole("button", { name: "Close agent" }).click();
  await openSettings();
  await expect(keyInput).toHaveValue("temporary-playground-key");
  const storedValues = await page.evaluate(() => [
    ...Object.values(localStorage),
    ...Object.values(sessionStorage),
  ]);
  for (const key of ["previous-local-key", "previous-session-key", "temporary-playground-key"]) {
    expect(JSON.stringify(storedValues)).not.toContain(key);
  }
  await page.reload();
  await openSettings();
  await expect(keyInput).toHaveValue("");
});

test("reveals a buffered paragraph on the page with a fading foreground", async ({ page }) => {
  const server = await startMockLlmServer({ chunkDelayMs: 0 });
  try {
    await page.emulateMedia({ reducedMotion: "no-preference" });
    await page.addInitScript(url => {
      localStorage.setItem("react-docx-playground.agent.settings", JSON.stringify({
        harness: "ai-sdk", provider: "google", models: { google: "gemini-4-neon" },
        baseURLs: { google: url + "/v1beta" }, streamEdits: true,
      }));
    }, server.url);
    await page.goto("/");
    await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
      name: "streaming.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: smokeDocx(),
    });
    const anchor = "Fidelity smoke page one";
    await expect(page.locator("[data-docx-paragraph-host]").filter({ hasText: anchor }).first()).toBeVisible();
    await page.getByRole("button", { name: "Open agent" }).click();
    await page.getByRole("button", { name: "Settings", exact: true }).click();
    await page.getByLabel("Google Gemini API key", { exact: true }).fill("mock-key");
    await page.getByRole("button", { name: "Back to the conversation" }).click();
    const text = "New words appear one at a time while the document is being edited.";
    await page.getByRole("textbox", { name: "Message the assistant" }).fill(`insert "${text}" after "${anchor}"`);
    const [result] = await Promise.all([
      page.evaluate(async expected => {
        const states = new Set<string>();
        let tinted = false;
        let background = false;
        let finished = false;
        const deadline = performance.now() + 12_000;
        while (performance.now() < deadline && !finished) {
          await new Promise(requestAnimationFrame);
          const paragraph = Array.from(document.querySelectorAll("[data-docx-paragraph-host]"))
            .find(el => el.textContent?.startsWith("New "));
          if (!paragraph) continue;
          const visible = Array.from(paragraph.querySelectorAll("[data-docx-text-start]"), el => el.textContent).join("");
          if (visible) states.add(visible);
          let active = false;
          for (const [name, ranges] of CSS.highlights) {
            if (!name.startsWith("docx-stream-")) continue;
            for (const range of ranges) {
              const element = range.startContainer.parentElement;
              if (!element || !paragraph.contains(element)) continue;
              active = true;
              const style = getComputedStyle(element, `::highlight(${name})`);
              tinted ||= style.color !== getComputedStyle(element).color;
              background ||= style.backgroundColor !== "rgba(0, 0, 0, 0)";
            }
          }
          finished = visible === expected && tinted && !active;
        }
        return { states: [...states], tinted, background, finished };
      }, text),
      page.getByRole("button", { name: "Send" }).click(),
    ]);
    expect(result.finished).toBe(true);
    expect(result.tinted).toBe(true);
    expect(result.background).toBe(false);
    expect(result.states.length).toBeGreaterThan(3);
    expect(result.states.every(value => text.startsWith(value))).toBe(true);
  } finally {
    await server.close();
  }
});

test("plays original Clippy sprites in the empty state and during agent activity", async ({ page }) => {
  const server = await startMockLlmServer({ chunkDelayMs: 75 });
  try {
    await page.emulateMedia({ reducedMotion: "no-preference" });
    await page.addInitScript(url => {
      localStorage.setItem("react-docx-playground.agent.settings", JSON.stringify({
        harness: "ai-sdk", provider: "openai", openaiApi: "responses", baseURLs: { openai: url + "/v1" },
      }));
      new MutationObserver(() => {
        for (const sprite of document.querySelectorAll<HTMLElement>("[data-clippy-sprite] > div")) {
          const animation = sprite.parentElement!.dataset.clippySprite!;
          if (!sessionStorage.getItem(animation) && sprite.style.backgroundImage.startsWith('url("data:image/png')
            && sprite.style.backgroundPosition && sprite.style.backgroundPosition !== "0px 0px") {
            sessionStorage.setItem(animation, sprite.style.backgroundPosition);
          }
        }
      }).observe(document, { subtree: true, childList: true, attributes: true, attributeFilter: ["style"] });
    }, server.url);
    await page.goto("/");
    await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
      name: "activity.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: smokeDocx(),
    });
    await expect(page.locator("[data-docx-paragraph-host]").filter({ hasText: "Fidelity smoke page one" }).first()).toBeVisible();
    const scripts = /\.m?js(?:\?|$)/;
    await page.route(scripts, route => route.abort());
    await page.getByRole("button", { name: "Open agent" }).click();
    const idle = page.locator('[data-clippy-sprite="IdleEyeBrowRaise"]');
    await expect(idle.locator("..").locator("img")).toHaveCount(0);
    await expect(idle.locator("..")).toHaveCSS("background-color", "rgba(0, 0, 0, 0)");
    await expect.poll(() => page.evaluate(() => sessionStorage.getItem("IdleEyeBrowRaise")))
      .toMatch(/^-\d+px -186px$/);
    const idleSheet = await idle.locator("div").evaluate(sprite => getComputedStyle(sprite).backgroundImage);
    await page.unroute(scripts);
    await page.emulateMedia({ reducedMotion: "reduce" });
    await expect(idle.locator("div")).toHaveCount(0);
    const still = page.locator('[data-clippy-sprite="IdleEyeBrowRaise"] + [data-clippy-first-frame]');
    await expect(still).toBeVisible();
    expect(await still.evaluate(sprite => getComputedStyle(sprite).backgroundImage)).toBe(idleSheet);
    await page.emulateMedia({ reducedMotion: "no-preference" });
    const composer = page.getByRole("textbox", { name: "Message the assistant" });
    const send = async (prompt: string) => {
      await composer.fill(prompt);
      await page.getByRole("button", { name: "Send", exact: true }).click();
    };
    await send('replace "page one" with "first page"');
    await expect(idle).toHaveCount(0);
    await expect.poll(() => page.evaluate(() => [
      sessionStorage.getItem("Thinking"), sessionStorage.getItem("CheckingSomething"),
      sessionStorage.getItem("Processing"), sessionStorage.getItem("Writing"),
    ])).toEqual([
      expect.stringMatching(/^-\d+px -93px$/),
      expect.stringMatching(/^-\d+px -1488px$/),
      expect.stringMatching(/^-\d+px -1023px$/),
      expect.stringMatching(/^-\d+px -1860px$/),
    ]);
    await expect(page.getByRole("button", { name: "Send", exact: true })).toBeVisible();
    await send('find "first page"');
    await expect.poll(() => page.evaluate(() => sessionStorage.getItem("Searching")))
      .toMatch(/^-\d+px -2511px$/);
    await expect(page.locator("[data-clippy-sprite] > div")).toHaveCount(0);

    await page.emulateMedia({ reducedMotion: "reduce" });
    await page.evaluate(() => sessionStorage.removeItem("Searching"));
    await send('find "first page"');
    await expect(page.locator('[data-clippy-sprite="Searching"] + [data-clippy-first-frame]')).toBeVisible();
    await expect(page.locator("[data-clippy-sprite] > div")).toHaveCount(0);
    await expect(page.locator("[data-clippy-sprite]")).toHaveCount(0);
    expect(await page.evaluate(() => sessionStorage.getItem("Searching"))).toBeNull();
  } finally {
    await server.close();
  }
});

test("shows an imported insertion and its break once without repeating them in the margin", async ({ page }) => {
  const added = "New first-page text";
  const xml = DOCUMENT_XML.replace(
    '<w:r><w:t>Fidelity smoke page one</w:t></w:r>',
    `<w:pPr><w:rPr><w:ins w:id="2" w:author="Editor"/></w:rPr></w:pPr>
     <w:ins w:id="1" w:author="Editor"><w:r><w:t>${added}</w:t></w:r></w:ins>`
  );
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "insertion.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: smokeDocx(xml),
  });
  const canvas = page.getByTestId("docx-editor-viewer");
  await expect(canvas.locator("[data-docx-paragraph-host]").filter({ hasText: added })).toBeVisible();
  await page.getByRole("tab", { name: "Review", exact: true }).click();
  await page.getByRole("switch", { name: /Show tracked changes/ }).click();
  const balloons = canvas.locator('[data-docx-gutter-annotation="tracked-change"]');
  await expect(canvas.locator('[data-docx-tracked-change="insertion"]').filter({ hasText: added }).first()).toBeVisible();
  await expect(page.getByRole("switch", { name: /Show tracked changes/ })).toHaveAccessibleName(/Show tracked changes\s*1$/);
  await expect(balloons).toHaveCount(0);
});

test("keeps attached images local and exports them only after approval", async ({ page }) => {
  const server = await startMockLlmServer({ chunkDelayMs: 0 });
  try {
    await page.addInitScript(url => {
      localStorage.setItem("react-docx-playground.agent.settings", JSON.stringify({
        harness: "ai-sdk", provider: "openai", trackChanges: true,
        openaiApi: "responses", baseURLs: { openai: url + "/v1" },
      }));
    }, server.url);
    await page.goto("/");
    await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
      name: "images.docx",
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: smokeDocx(),
    });
    const canvas = page.getByTestId("docx-editor-viewer");
    await expect(canvas).toContainText("Fidelity smoke page one");
    const button = (name: string) => page.getByRole("button", { name, exact: true });
    const download = async () => {
      const event = page.waitForEvent("download");
      await button("Download").click();
      const saved = await event;
      return parseDocx(await readFile((await saved.path())!));
    };
    await button("Open agent").click();
    const picker = page.waitForEvent("filechooser");
    await button("Attach images").click();
    const png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR4nGP4z8DwHwAFAAH/iZk9HQAAAABJRU5ErkJggg==";
    const name = "local-picture.png";
    await (await picker).setFiles({ name, mimeType: "image/png", buffer: Buffer.from(png, "base64") });
    await expect(button("Remove image " + name)).toBeVisible();
    const composer = page.getByRole("textbox", { name: "Message the assistant" });
    await composer.fill('image "image-1" at "Fidelity smoke page one"');
    await expect(button("Send")).toBeDisabled();
    await expect(page.getByText(/To insert images, enable Propose edits/)).toBeVisible();
    await button("Propose edits").click();
    await button("Send").click();
    const review = page.getByRole("region", { name: "Proposed edits" });
    await expect(review).toContainText("before downloading");
    await expect(button("Remove image " + name)).toHaveCount(0);
    const picture = canvas.locator("[data-docx-image-location]").first();
    await expect(picture).toBeVisible();
    const requests = JSON.stringify(server.requests);
    expect(requests).not.toContain(name);
    expect(requests).not.toContain(png);
    expect((await download()).binaryAssets.size).toBe(0);
    await review.getByRole("button", { name: "Accept", exact: true }).click();
    await expect(picture).toBeVisible();
    const saved = await download();
    expect(saved.parts.get("word/document.xml")!.content).toContain("<w:drawing>");
    expect([...saved.binaryAssets.values()].map(bytes => Buffer.from(bytes).toString("base64"))).toContain(png);
  } finally {
    await server.close();
  }
});

for (const harness of ["ai-sdk", "openai-sdk", "anthropic-sdk", "langchain", "google-adk"] as const) {
  test(`inserts at both edges of a split page with ${harness}`, async ({ page }) => {
    const server = await startMockLlmServer({ chunkDelayMs: 0 });
    try {
      await page.addInitScript(({ url, harness }) => {
        const provider = harness === "anthropic-sdk" ? "anthropic" : harness === "google-adk" ? "google" : "openai";
        localStorage.setItem("react-docx-playground.agent.settings", JSON.stringify({
          harness, provider, openaiApi: "responses", baseURLs: { openai: url + "/v1", anthropic: url, google: url + "/v1beta" },
        }));
      }, { url: server.url, harness });
      const body = Array.from({ length: 1400 }, (_, i) => `word${i}`).join(" ");
      const xml = DOCUMENT_XML.replace(/<w:p>[\s\S]*?<w:sectPr>/, `<w:p><w:r><w:t>${body}</w:t></w:r></w:p><w:sectPr>`);
      await page.goto("/");
      await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
        name: "pages.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        buffer: Buffer.from(createZip([{ name: "[Content_Types].xml", content: CONTENT_TYPES_XML },
          { name: "_rels/.rels", content: ROOT_RELATIONSHIPS_XML }, { name: "word/document.xml", content: xml }])),
      });
      await page.getByRole("button", { name: "Open agent" }).click();
      const spans = page.locator('[data-docx-page-index="1"] [data-docx-paragraph-host] [data-docx-text-start]');
      await expect(spans.first()).toBeAttached();
      const boundaries = await spans.evaluateAll(nodes => ({
        start: Number(nodes[0]!.getAttribute("data-docx-text-start")),
        end: Number(nodes.at(-1)!.getAttribute("data-docx-text-end")),
      }));
      expect(boundaries.start).toBeGreaterThan(0);
      expect(boundaries.end).toBeLessThan(body.length);
      const send = async (prompt: string, count: number) => {
        await page.getByRole("textbox", { name: "Message the assistant" }).fill(prompt);
        await page.getByRole("button", { name: "Send", exact: true }).click();
        await expect(page.getByText("Page edit complete.", { exact: true })).toHaveCount(count);
      };
      const saved = async () => {
        const download = page.waitForEvent("download");
        await page.getByRole("button", { name: "Download" }).click();
        const bytes = await readFile((await (await download).path())!);
        const content = (await parseDocx(bytes)).parts.get("word/document.xml")!.content;
        return [...content.matchAll(/<w:p(?:\s[^>]*)?>([\s\S]*?)<\/w:p>/g)].map(match =>
          [...match[1]!.matchAll(/<w:t(?:\s[^>]*)?>([\s\S]*?)<\/w:t>/g)].map(text => text[1]).join(""));
      };
      await send('insert text "TOP MARK " at top of page 2', 1);
      const read = server.requests.flatMap(request => request.conversation)
        .find(message => message.role === "tool" && message.name === "docx_read");
      const reported = read?.text.match(/\[[^\]]+\] ([^\n]*)/)?.[1];
      expect(reported?.trimEnd()).toBe(body.slice(boundaries.start, boundaries.end).trimEnd());
      const afterTop = body.slice(0, boundaries.start) + "TOP MARK " + body.slice(boundaries.start);
      expect(await saved()).toEqual([afterTop]);
      const third = page.locator('[data-docx-page-index="2"] [data-docx-paragraph-host] [data-docx-text-start]').first();
      await expect(third).toBeAttached();
      const end = Number(await third.getAttribute("data-docx-text-start"));
      await send('insert paragraph "END MARK" at end of page 2', 2);
      expect(await saved()).toEqual([afterTop.slice(0, end), "END MARK", afterTop.slice(end)]);
    } finally {
      await server.close();
    }
  });

  test(`reviews proposed edits and tracks direct edits with ${harness}`, async ({ page }) => {
    const server = await startMockLlmServer({ chunkDelayMs: 0 });
    try {
      await page.addInitScript(({ url, harness }) => {
        localStorage.setItem("react-docx-playground.agent.settings", JSON.stringify({
          harness, provider: harness === "anthropic-sdk" ? "anthropic" : harness === "google-adk" ? "google" : "openai",
          openaiApi: "responses", baseURLs: { openai: url + "/v1", anthropic: url, google: url + "/v1beta" },
        }));
      }, { url: server.url, harness });
      await page.goto("/");
      await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
        name: "review.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
        buffer: smokeDocx(),
      });
      const paragraph = page.locator("[data-docx-paragraph-host]").filter({ hasText: "Fidelity smoke page one" }).first();
      await expect(paragraph).toBeVisible();
      await page.getByRole("button", { name: "Open agent" }).click();
      const mode = page.getByRole("button", { name: "Propose edits" });
      await mode.click();
      await expect(mode).toHaveAttribute("aria-pressed", "true");
      const composer = page.getByRole("textbox", { name: "Message the assistant" });
      const review = page.getByRole("region", { name: "Proposed edits" });
      const send = async (prompt: string) => {
        await composer.fill(prompt);
        await expect(composer).toHaveValue(prompt, { timeout: 2000 });
        await expect(composer).toBeFocused();
        await page.getByRole("button", { name: "Send", exact: true }).click();
        await expect(review).toBeVisible();
      };
      await send('replace "page one" with "early version"');
      await expect(review.locator("ins")).toHaveText(["early version"]);
      await send('replace "early version" with "first page" and replace "page two" with "second page"');
      await expect(page.getByRole("button", { name: "Send", exact: true })).toBeVisible();
      await expect(review).toHaveCount(1);
      await expect(review.locator("ins")).toHaveText(["early version", "first page", "second page"]);
      const canvas = page.getByTestId("docx-editor-viewer");
      const deletion = canvas.locator('[data-docx-tracked-change="deletion"]').filter({ hasText: "page one" }).first();
      const proposedInsertion = canvas.locator('[data-docx-tracked-change="insertion"]').filter({ hasText: "first page" }).first();
      await expect(deletion).toBeVisible();
      await expect(deletion).toHaveCSS("text-decoration-line", "line-through");
      await expect(deletion).toHaveCSS("color", "rgb(185, 28, 28)");
      await expect(proposedInsertion).toBeVisible();
      await expect(proposedInsertion).toHaveCSS("text-decoration-line", "underline");
      await expect(proposedInsertion).toHaveCSS("color", "rgb(21, 128, 61)");
      await page.getByRole("tab", { name: "Review", exact: true }).click();
      const showRevisions = page.getByRole("switch", { name: /Show tracked changes/ });
      const balloons = canvas.locator('[data-docx-gutter-annotation="tracked-change"]');
      await showRevisions.click();
      await expect(proposedInsertion).toBeVisible();
      await expect(balloons.filter({ hasText: "Inserted:" })).toHaveCount(0);
      await expect(balloons.filter({ hasText: "Deleted: page one" })).toBeVisible();
      await showRevisions.click();
      await expect(balloons).toHaveCount(0);
      await expect(canvas.locator('[data-docx-tracked-change="deletion"]').first()).toBeVisible();
      const first = canvas.locator("[data-docx-paragraph-host]").first();
      await first.click();
      await page.keyboard.press("Home");
      await page.keyboard.type("My ");
      await expect(first).toContainText("My Fidelity smoke page one");
      await expect(review).toBeVisible();
      await composer.focus();
      await expect(canvas.locator('[data-docx-tracked-change="insertion"]').first()).toBeVisible();
      const downloadEvent = page.waitForEvent("download");
      await page.getByRole("button", { name: "Download" }).click();
      const downloaded = await downloadEvent;
      const bytes = await readFile((await downloaded.path())!);
      const xml = (await parseDocx(bytes)).parts.get("word/document.xml")!.content;
      expect(xml).toContain("<w:ins ");
      expect(xml).toContain("<w:delText");
      expect(xml).toContain("My Fidelity");
      expect(xml).toContain("page one</w:delText>");
      expect(xml).toContain("first page</w:t>");
      expect(xml).not.toContain("early version");
      expect(xml.match(/<w:ins\b[^>]*>[\s\S]*?<\/w:ins>/g)?.join("")).not.toContain("My ");
      await expect(review.locator("del")).toHaveText(["page one", "early version", "page two"]);
      await review.getByRole("checkbox").nth(2).uncheck();
      await page.getByRole("button", { name: "Close agent" }).click();
      await page.getByRole("button", { name: "Open agent" }).click();
      await expect(review.getByRole("checkbox").nth(2)).not.toBeChecked();
      await review.getByRole("button", { name: "Accept selected (2)" }).click();
      const edited = page.locator("[data-docx-paragraph-host]").filter({ hasText: "Fidelity smoke first page" }).first();
      await expect(edited).toBeVisible();
      await expect(canvas.locator("[data-docx-tracked-change]")).toHaveCount(0);
      await expect(page.getByText("Accepted 2 of 3 edits", { exact: true })).toBeVisible();
      await first.click();
      await page.keyboard.press("ControlOrMeta+z");
      await expect(first).toContainText("My Fidelity smoke page one");
      await page.keyboard.press("ControlOrMeta+Shift+z");
      await expect(first).toContainText("My Fidelity smoke first page");
      await send('replace "first page" with "rejected wording"');
      await review.getByRole("button", { name: "Reject", exact: true }).click();
      await expect(page.getByText("Rejected edit", { exact: true })).toBeVisible();
      await expect(edited).toBeVisible();
      await expect(page.locator("[data-docx-paragraph-host]").filter({ hasText: "page two" }).first()).toBeVisible();
      await send('bold "first page" and table after "page two"');
      await expect(review.getByText("Format text", { exact: true })).toBeVisible();
      await expect(review.getByText("Insert table", { exact: true })).toBeVisible();
      const pendingDownload = page.waitForEvent("download");
      await page.getByRole("button", { name: "Download" }).click();
      const pending = await readFile((await (await pendingDownload).path())!);
      const pendingXml = (await parseDocx(pending)).parts.get("word/document.xml")!.content;
      expect(pendingXml).toContain("<w:rPrChange ");
      expect(pendingXml).toMatch(/<w:trPr><w:ins /);
      expect(pendingXml).toContain("<w:tblBorders>");
      expect(pendingXml).toMatch(/<w:insideH [^>]*w:val="single"/);
      expect(pendingXml).toMatch(/<w:insideV [^>]*w:val="single"/);
      await review.getByRole("button", { name: "Reject all", exact: true }).click();
      await expect(review).toHaveCount(0);
      await mode.click();
      await page.getByRole("button", { name: "Settings", exact: true }).click();
      await page.getByRole("switch", { name: /Track direct edits in Word/ }).click();
      await page.getByRole("button", { name: "Back to the conversation" }).click();
      const replacement = "revised wording in this text";
      await composer.fill(`replace "first page" with "${replacement}"`);
      await page.emulateMedia({ reducedMotion: "no-preference" });
      const [revealed] = await Promise.all([
        page.evaluate(async () => {
          const suffixes = new Set<string>();
          const deadline = performance.now() + 6000;
          while (performance.now() < deadline) {
            await new Promise(requestAnimationFrame);
            const reveal = [...CSS.highlights].find(([name]) => name.startsWith("docx-reveal-"));
            if (reveal) {
              const hidden = [...reveal[1]].map(range => range.toString()).join("");
              if (hidden) suffixes.add(hidden);
            } else if (suffixes.size) break;
          }
          return [...suffixes];
        }),
        page.getByRole("button", { name: "Send", exact: true }).click(),
      ]);
      expect(revealed.length).toBeGreaterThan(1);
      expect(revealed.every(suffix => replacement.endsWith(suffix))).toBe(true);
      await expect(showRevisions).not.toBeChecked();
      await expect(first).toHaveText(`My Fidelity smoke ${replacement}`);
      await expect(first).toHaveAttribute("contenteditable", "true");
      await expect(canvas.locator("[data-docx-tracked-change]")).toHaveCount(0);
      await expect(canvas.locator("[data-docx-revision-bar]:visible")).toHaveCount(0);
      await expect(review).toHaveCount(0);
      await showRevisions.click();
      await expect(canvas.locator('[data-docx-tracked-change="insertion"]').filter({ hasText: replacement }).first()).toBeVisible();
      await expect(balloons.filter({ hasText: "Inserted:" })).toHaveCount(0);
      await expect(balloons.filter({ hasText: "Deleted: first page" })).toBeVisible();
      await showRevisions.click();
      await expect(balloons).toHaveCount(0);
      const revised = canvas.locator("[data-docx-paragraph-host]").filter({ hasText: "revised wording" }).first();
      await revised.click();
      await page.keyboard.press("End");
      await page.keyboard.type(" by hand");
      await expect(revised).toContainText(`${replacement} by hand`);
      const manualDownload = page.waitForEvent("download");
      await page.getByRole("button", { name: "Download" }).click();
      const updated = await readFile((await (await manualDownload).path())!);
      const updatedXml = (await parseDocx(updated)).parts.get("word/document.xml")!.content;
      expect(updatedXml).toContain(" by hand");
      const insertion = updatedXml.match(/<w:ins\b[^>]*>[\s\S]*?<\/w:ins>/g)?.join("");
      expect(insertion).toContain("revised wording");
      expect(insertion).not.toContain("by hand");
      expect(updatedXml).toMatch(/<w:delText[^>]*>first page<\/w:delText>/);
    } finally {
      await server.close();
    }
  });
}

test("distinguishes a proposal from earlier revisions and applies the next direct edit immediately", async ({ page }) => {
  const server = await startMockLlmServer({ chunkDelayMs: 0 });
  try {
    await page.addInitScript(url => {
      localStorage.setItem("react-docx-playground.agent.settings", JSON.stringify({
        harness: "ai-sdk", provider: "openai", openaiApi: "responses", baseURLs: { openai: url + "/v1" },
      }));
    }, server.url);
    await page.goto("/");
    const xml = DOCUMENT_XML.replace(
      "<w:r><w:t>Fidelity smoke page two</w:t></w:r>",
      '<w:ins w:id="7" w:author="Assistant"><w:r><w:t>Earlier insertion</w:t></w:r></w:ins>'
    );
    await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
      name: "revisions.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: smokeDocx(xml),
    });
    const viewer = page.getByTestId("docx-editor-viewer");
    const first = viewer.locator("[data-docx-paragraph-host]").first();
    await expect(first).toHaveText("Fidelity smoke page one");
    await page.getByRole("button", { name: "Open agent" }).click();
    const mode = page.getByRole("button", { name: "Propose edits" });
    const review = page.getByRole("region", { name: "Proposed edits" });
    const replace = async (text: string) => {
      await page.getByRole("textbox", { name: "Message the assistant" }).fill(`replace "page one" with "${text}"`);
      await page.getByRole("button", { name: "Send", exact: true }).click();
    };
    await mode.click();
    await replace("pending text");
    const insertions = viewer.locator('[data-docx-tracked-change="insertion"]');
    await expect(insertions.filter({ hasText: "pending text" })).toHaveCSS("color", "rgb(21, 128, 61)");
    await expect(insertions.filter({ hasText: "Earlier insertion" })).toHaveCSS("color", "rgb(112, 48, 160)");
    await review.getByRole("button", { name: "Reject", exact: true }).click();
    await mode.click();
    await expect(mode).toHaveAttribute("aria-pressed", "false");
    await replace("direct text");
    await expect(first).toHaveText("Fidelity smoke direct text");
    await expect(viewer.locator("[data-docx-tracked-change]")).toHaveCount(0);
    await expect(review).toHaveCount(0);
  } finally {
    await server.close();
  }
});

test("edits unchanged text between two inline proposals at the clicked position", async ({ page }) => {
  const server = await startMockLlmServer({ chunkDelayMs: 0 });
  try {
    await page.addInitScript(url => {
      localStorage.setItem("react-docx-playground.agent.settings", JSON.stringify({
        harness: "ai-sdk", provider: "openai", openaiApi: "responses", baseURLs: { openai: url + "/v1" },
      }));
    }, server.url);
    await page.goto("/");
    await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
      name: "inline.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: smokeDocx(),
    });
    const first = page.locator("[data-docx-page-surface] [data-docx-paragraph-host]").first();
    await expect(first).toHaveText("Fidelity smoke page one");
    await page.getByRole("button", { name: "Open agent" }).click();
    await page.getByRole("button", { name: "Propose edits" }).click();
    await page.getByRole("textbox", { name: "Message the assistant" }).fill(
      'replace "Fidelity" with "Quick" and replace "page one" with "test"'
    );
    await page.getByRole("button", { name: "Send", exact: true }).click();
    const review = page.getByRole("region", { name: "Proposed edits" });
    await expect(review.locator("ins")).toHaveText(["Quick", "test"]);
    await expect(first.locator('[data-docx-tracked-change="insertion"]').first()).toBeVisible();
    const point = await first.evaluate(host => {
      const walker = document.createTreeWalker(host, NodeFilter.SHOW_TEXT);
      while (walker.nextNode()) {
        const node = walker.currentNode;
        const start = node.textContent?.indexOf("smoke") ?? -1;
        if (start < 0) continue;
        const range = document.createRange();
        range.setStart(node, start + 4);
        range.setEnd(node, start + 5);
        const rect = range.getBoundingClientRect();
        return { x: rect.right - 1, y: rect.top + rect.height / 2 };
      }
      throw new Error("Unchanged text is missing");
    });
    await page.mouse.click(point.x, point.y);
    await page.keyboard.type(" manual");
    await expect(first).toContainText("Fidelity smoke manual page one");
    await review.getByRole("button", { name: "Accept all" }).click();
    await expect(first).toHaveText("Quick smoke manual test");
  } finally {
    await server.close();
  }
});

test("keeps the blinking caret aligned with the active text across line spacing and zoom", async ({ page }) => {
  const run = (text: string, size: number) =>
    `<w:r><w:rPr><w:sz w:val="${size}"/></w:rPr><w:t>${text}</w:t></w:r>`;
  const xml = DOCUMENT_XML.replace(/<w:p>[\s\S]*?<w:sectPr>/, `
    <w:p><w:pPr><w:spacing w:line="360" w:lineRule="auto"/></w:pPr>${run("Body", 22)}</w:p>
    <w:p><w:pPr><w:spacing w:line="720" w:lineRule="exact"/></w:pPr>${run("Large", 44)}${run("Small", 20)}</w:p>
    <w:sectPr>`);
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "caret.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: smokeDocx(xml),
  });
  const paragraphs = page.locator("[data-docx-page-surface] [data-docx-paragraph-host]");
  await expect(paragraphs.first()).toHaveText("Body");
  await page.evaluate(() => document.fonts.ready);
  const checkCaret = async (paragraph: Locator, edge: "Home" | "End") => {
    await page.keyboard.press(edge);
    await expect(paragraph.locator("[data-docx-wrapped-caret]")).toBeAttached();
    const errors = await paragraph.evaluate((host, edge) => {
      const caret = host.querySelector("[data-docx-wrapped-caret]")!.getBoundingClientRect();
      const runs = host.querySelectorAll("[data-docx-text-start]");
      const range = document.createRange();
      range.selectNodeContents(runs[edge === "Home" ? 0 : runs.length - 1]!);
      const text = range.getBoundingClientRect();
      return [
        Math.abs(caret.top - text.top),
        Math.abs(caret.bottom - text.bottom),
        Math.abs(caret.left - (edge === "Home" ? text.left : text.right)),
      ];
    }, edge);
    expect(Math.max(...errors)).toBeLessThan(1);
  };
  await paragraphs.first().click();
  await page.keyboard.press("End");
  await page.keyboard.type(" text");
  await checkCaret(paragraphs.first(), "End");
  await paragraphs.nth(1).click();
  await checkCaret(paragraphs.nth(1), "Home");
  await checkCaret(paragraphs.nth(1), "End");
  await page.getByRole("combobox", { name: "Zoom", exact: true }).click();
  await page.getByRole("option", { name: "125%", exact: true }).click();
  await expect(page.locator("[data-docx-editor-root]")).toHaveAttribute("data-docx-resolved-zoom", "125");
  await paragraphs.nth(1).click();
  await checkCaret(paragraphs.nth(1), "End");
});

test("keeps automatic text lines clear while honoring explicit exact spacing", async ({ page }) => {
  const paragraph = (rule: string, spacing: number) => `<w:p><w:pPr><w:jc w:val="both"/><w:spacing w:line="${spacing}" w:lineRule="${rule}"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Verdana" w:hAnsi="Verdana"/><w:sz w:val="21"/></w:rPr><w:t>Upper glyphs</w:t><w:br/><w:t>Lower glyphs</w:t></w:r></w:p>`;
  const xml = DOCUMENT_XML.replace(
    /<w:p>[\s\S]*?<w:sectPr>/,
    `${paragraph("auto", 240)}${paragraph("auto", 237)}${paragraph("exact", 120)}<w:sectPr>`
  );
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "line-height.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: Buffer.from(createZip([
      { name: "[Content_Types].xml", content: CONTENT_TYPES_XML },
      { name: "_rels/.rels", content: ROOT_RELATIONSHIPS_XML },
      { name: "word/document.xml", content: xml },
    ])),
  });
  const paragraphs = page.locator('[data-docx-paragraph-kind="paragraph"][data-docx-paragraph-host]');
  await expect(paragraphs.first()).toContainText("Upper glyphs", { timeout: 20_000 });
  await page.evaluate(() => document.fonts.ready);
  const geometry = await paragraphs.evaluateAll(elements => elements.slice(0, 3).map(element => {
    const style = getComputedStyle(element);
    const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
    const tops: number[] = [];
    while (walker.nextNode()) {
      const node = walker.currentNode;
      if (!node.textContent?.includes("glyphs")) continue;
      const range = document.createRange();
      range.selectNodeContents(node);
      for (const rect of range.getClientRects()) if (rect.width > 0) tops.push(rect.top);
    }
    const rows = [...new Set(tops.map(top => Math.round(top * 64) / 64))].sort((a, b) => a - b);
    return { lineHeight: parseFloat(style.lineHeight), family: style.fontFamily.toLowerCase(), advance: rows[1]! - rows[0]! };
  }));
  expect(geometry).toHaveLength(3);
  expect(geometry[0]!.family).toContain("verdana");
  expect(geometry[0]!.lineHeight).toBeGreaterThan(14);
  expect(geometry[0]!.advance).toBeGreaterThan(14);
  expect(geometry[1]!.advance).toBeGreaterThan(14);
  expect(geometry[1]!.advance / geometry[0]!.advance).toBeCloseTo(237 / 240, 2);
  expect(geometry[2]!.lineHeight).toBe(8);
  expect(geometry[2]!.advance).toBeCloseTo(8, 1);
});

test("preserves merged columns and rotated text across page fragments", async ({ page }) => {
  const rows = Array.from({ length: 8 }, (_, index) => `<w:tr><w:trPr><w:trHeight w:val="1200" w:hRule="exact"/><w:cantSplit/></w:trPr><w:tc><w:tcPr><w:tcW w:w="600" w:type="dxa"/><w:vMerge ${index === 0 ? 'w:val="restart"' : ""}/>${index === 0 ? '<w:textDirection w:val="btLr"/><w:vAlign w:val="center"/>' : ""}</w:tcPr><w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:t>${index === 0 ? "Vertical label" : ""}</w:t></w:r></w:p></w:tc><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Row ${index + 1}</w:t></w:r></w:p></w:tc></w:tr>`).join("");
  const xml = DOCUMENT_XML.replace(/<w:p>[\s\S]*?<w:sectPr>/,
    `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="600"/><w:gridCol w:w="3000"/></w:tblGrid>${rows}</w:tbl><w:sectPr>`)
    .replace('w:h="15840"', 'w:h="7200"');
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "merged-vertical.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: Buffer.from(createZip([
      { name: "[Content_Types].xml", content: CONTENT_TYPES_XML },
      { name: "_rels/.rels", content: ROOT_RELATIONSHIPS_XML },
      { name: "word/document.xml", content: xml },
    ])),
  });
  const fragments = page.locator('[data-docx-merged-fragment]');
  const toggle = page.getByText("Read only", { exact: true }).locator("..").getByRole("switch");
  await toggle.click();
  await expect(fragments.first()).toBeVisible({ timeout: 20_000 });
  await expect.poll(() => fragments.count()).toBeGreaterThan(1);
  const geometry = await page.locator('[data-docx-page-surface]').evaluateAll(surfaces => surfaces.flatMap(surface => {
    const row = surface.querySelector('tr[data-docx-row-index]');
    if (!row) return [];
    const cells = [...row.querySelectorAll(':scope > td')];
    const first = cells[0]!.getBoundingClientRect(), second = cells[1]!.getBoundingClientRect();
    const flow = row.querySelector('[data-docx-merged-fragment] [style*="writing-mode"]');
    return [{ cells: cells.length, leftWidth: first.width, gap: second.left - first.right,
      direction: flow ? getComputedStyle(flow).writingMode : null,
      orientation: flow ? getComputedStyle(flow).textOrientation : null }];
  }));
  expect(geometry.length).toBeGreaterThan(1);
  for (const fragment of geometry) {
    expect(fragment.cells).toBe(2);
    expect(fragment.leftWidth).toBeCloseTo(40, 0);
    expect(Math.abs(fragment.gap)).toBeLessThan(1);
    expect(fragment.direction).toBe("vertical-rl");
    expect(fragment.orientation).toBe("sideways");
  }
  await toggle.click();
  const anchor = page.locator('td[data-docx-row-index="0"][data-docx-cell-index="0"]').first();
  await anchor.click({ position: { x: 15, y: 20 } });
  const input = anchor.locator('[contenteditable="true"][data-docx-cell-key]');
  await expect(input).toBeVisible();
  const paragraph = input.locator('[data-docx-paragraph-host]').first();
  await selectTextOffsets(paragraph, 0, "Vertical label".length);
  await page.keyboard.insertText("Updated vertical label");
  await expect(paragraph).toHaveText("Updated vertical label");
  await input.blur();
  await toggle.click();
  await expect(fragments.first()).toContainText("Updated vertical label");
  await expect(fragments.first().locator('[style*="writing-mode"]')).toHaveCSS("writing-mode", "vertical-rl");
});

test("keeps paragraph-relative drawings at the body margin beside a page background", async ({ page }) => {
  const drawing = (name: string, pageAnchor: boolean, width: number, height: number) => `<w:r><w:drawing><wp:anchor behindDoc="${pageAnchor ? 1 : 0}" distL="0" distR="0" distT="0" distB="0"><wp:positionH relativeFrom="${pageAnchor ? "page" : "column"}"><wp:posOffset>0</wp:posOffset></wp:positionH><wp:positionV relativeFrom="${pageAnchor ? "page" : "paragraph"}"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${width * 9525}" cy="${height * 9525}"/>${pageAnchor ? "<wp:wrapNone/>" : '<wp:wrapSquare wrapText="bothSides"/>'}<wp:docPr id="${pageAnchor ? 1 : 2}" name="${name}"/><a:graphic><a:graphicData><pic:pic><pic:blipFill><a:blip r:embed="rId1"/></pic:blipFill></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`;
  const xml = DOCUMENT_XML.replace('<w:document ', '<w:document xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ')
    .replace(/<w:p>[\s\S]*?<w:sectPr>/, `<w:p>${drawing("Background", true, 816, 1056)}${drawing("Foreground", false, 80, 24)}</w:p><w:sectPr>`);
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "drawing-origins.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: Buffer.from(createZip([
      { name: "[Content_Types].xml", content: CONTENT_TYPES_XML.replace("</Types>", '<Default Extension="svg" ContentType="image/svg+xml"/></Types>') },
      { name: "_rels/.rels", content: ROOT_RELATIONSHIPS_XML },
      { name: "word/document.xml", content: xml },
      { name: "word/_rels/document.xml.rels", content: '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/shape.svg"/></Relationships>' },
      { name: "word/media/shape.svg", content: '<svg xmlns="http://www.w3.org/2000/svg" width="80" height="24"><rect width="80" height="24" fill="blue"/></svg>' },
    ])),
  });
  const image = page.getByRole("img", { name: "Foreground", exact: true });
  await expect(image).toBeVisible({ timeout: 20_000 });
  const point = await image.evaluate(element => {
    const surface = element.closest('[data-docx-page-surface]')!;
    const p = surface.getBoundingClientRect(), r = element.getBoundingClientRect();
    const scale = p.width / 816;
    return { x: (r.left - p.left) / scale, y: (r.top - p.top) / scale };
  });
  expect(point.x).toBeCloseTo(96, 0);
  expect(point.y).toBeCloseTo(96, 0);
});

async function selectTextOffsets(
  paragraph: Locator,
  startOffset: number,
  endOffset: number
): Promise<void> {
  const wrappedSurface = paragraph.locator(
    '[data-docx-wrapped-paragraph-root="true"]'
  );
  if (await wrappedSurface.count()) {
    await wrappedSurface.click();
    const input = wrappedSurface.getByRole("textbox", {
      name: "Wrapped paragraph text",
    });
    await expect(input).toBeFocused();
    await input.evaluate(
      (element, offsets) => {
        const textarea = element as HTMLTextAreaElement;
        textarea.setSelectionRange(offsets.startOffset, offsets.endOffset);
        textarea.dispatchEvent(new KeyboardEvent("keyup", { bubbles: true }));
      },
      { startOffset, endOffset }
    );
    return;
  }
  await paragraph.evaluate(
    (element, offsets) => {
      const resolvePosition = (targetOffset: number): [Node, number] => {
        const walker = document.createTreeWalker(element, NodeFilter.SHOW_TEXT);
        let cursor = 0;
        let lastTextNode: Text | undefined;
        while (walker.nextNode()) {
          const textNode = walker.currentNode;
          if (!(textNode instanceof Text)) {
            continue;
          }
          lastTextNode = textNode;
          const nextCursor = cursor + textNode.data.length;
          if (targetOffset <= nextCursor) {
            return [textNode, Math.max(0, targetOffset - cursor)];
          }
          cursor = nextCursor;
        }
        if (!lastTextNode) {
          throw new Error("Expected editable paragraph text");
        }
        return [lastTextNode, lastTextNode.data.length];
      };

      const [startNode, start] = resolvePosition(offsets.startOffset);
      const [endNode, end] = resolvePosition(offsets.endOffset);
      element.focus();
      const selection = window.getSelection();
      if (!selection) {
        throw new Error("Selection API is unavailable");
      }
      selection.setBaseAndExtent(startNode, start, endNode, end);
      element.dispatchEvent(new MouseEvent("mouseup", { bubbles: true }));
    },
    { startOffset, endOffset }
  );
}

test("repaginates when rendered body text would cross the physical page edge", async ({ page }) => {
  const lines = Array.from({ length: 22 }, (_, i) => `Body line ${i + 1}`);
  const body = lines.map(text => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`).join("");
  await page.goto("/");
  await page.addStyleTag({
    content: "[data-docx-page-body] [data-docx-paragraph-host] { min-height: 52px }",
  });
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "flow.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: smokeDocx(DOCUMENT_XML.replace(/<w:p>[\s\S]*?<w:sectPr>/, body + "<w:sectPr>")),
  });
  const paragraphs = page.locator("[data-docx-page-body] [data-docx-paragraph-host]");
  await expect(paragraphs.last()).toHaveText(lines.at(-1)!);
  await expect.poll(() => paragraphs.evaluateAll(elements => elements.filter(element => {
    const page = element.closest("[data-docx-page-surface]")!;
    return element.getBoundingClientRect().bottom > page.getBoundingClientRect().bottom + 1;
  }).length)).toBe(0);
  await expect(paragraphs).toHaveText(lines);
  expect(await page.locator("[data-docx-page-surface]").count()).toBeGreaterThan(1);
});

test("keeps later page boundaries aligned after replacing across sections and pressing Enter", async ({ page }) => {
  const section = '<w:sectPr><w:type w:val="nextPage"/><w:pgSz w:w="12240" w:h="15840"/></w:sectPr>';
  const paragraph = (text: string, end = false) =>
    `<w:p>${end ? "<w:pPr>" + section + "</w:pPr>" : ""}<w:r><w:t>${text}</w:t></w:r></w:p>`;
  const body = paragraph("First") + paragraph("Second", true) + paragraph("Third") +
    paragraph("Fourth") + paragraph("Fifth", true) + paragraph("Sixth");
  const input = page.locator('input[type="file"][accept*=".doc"]');
  const load = (buffer: Buffer) => input.setInputFiles({
    name: "sections.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer,
  });
  await page.goto("/");
  await load(smokeDocx(DOCUMENT_XML.replace(/<w:p>[\s\S]*?<w:sectPr>/, body + "<w:sectPr>")));
  const pages = page.locator("[data-docx-page-surface] [data-docx-page-body]");
  await expect(pages).toHaveCount(3);
  const paragraphs = pages.locator('[data-docx-paragraph-host][data-docx-paragraph-kind="paragraph"]');
  await selectTextOffsets(paragraphs.first(), 2, 2);
  for (let i = 0; i < 3; i++) await page.keyboard.press("Shift+ArrowDown");
  await expect.poll(() => page.evaluate(() =>
    (window as any).__DOCX_TEST_HOOKS__.getActionState().activeTextRange?.end.location.nodeIndex
  )).toBe(3);
  await page.keyboard.type("x");
  await expect(pages).toHaveCount(2);
  await expect(pages.first()).toContainText("Fix");
  await expect(pages.last()).toHaveText("Sixth");
  await page.keyboard.press("Enter");
  await expect(pages.first()).toContainText("Fifth");
  await expect(pages.last()).toHaveText("Sixth");
  const download = page.waitForEvent("download");
  await page.getByRole("button", { name: "Download", exact: true }).click();
  const bytes = await readFile((await (await download).path())!);
  await page.reload();
  await load(bytes);
  await expect(pages).toHaveCount(2);
  await expect(pages.first()).toContainText("Fifth");
  await expect(pages.last()).toHaveText("Sixth");
});

test("uses the following style only when Enter ends the paragraph", async ({ page }) => {
  const heading = (style: string, text: string) =>
    `<w:p><w:pPr><w:pStyle w:val="${style}"/></w:pPr><w:r><w:rPr><w:b/><w:sz w:val="44"/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
  const styles = `<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <w:style w:type="paragraph" w:styleId="Normal" w:default="1"><w:name w:val="Normal"/></w:style>
    <w:style w:type="paragraph" w:styleId="Lead"><w:name w:val="Lead"/><w:next w:val="Body"/></w:style>
    <w:style w:type="paragraph" w:styleId="Body"><w:name w:val="Body"/><w:rPr><w:i/><w:sz w:val="20"/></w:rPr></w:style>
  </w:styles>`;
  const xml = DOCUMENT_XML.replace(/<w:p>[\s\S]*?<w:sectPr>/,
    heading("Heading1", "First title") + heading("Lead", "Second title") + "<w:sectPr>");
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "styles.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: Buffer.from(createZip([
      { name: "[Content_Types].xml", content: CONTENT_TYPES_XML.replace("</Types>",
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>') },
      { name: "_rels/.rels", content: ROOT_RELATIONSHIPS_XML },
      { name: "word/_rels/document.xml.rels", content: ROOT_RELATIONSHIPS_XML.replace(
        'officeDocument" Target="word/document.xml"', 'styles" Target="styles.xml"') },
      { name: "word/document.xml", content: xml },
      { name: "word/styles.xml", content: styles },
    ])),
  });
  const body = page.locator('[data-docx-page-surface] [data-docx-paragraph-kind="paragraph"]');
  await expect(body.first()).toHaveText("First title");
  await selectTextOffsets(body.first(), 6, 6);
  await page.keyboard.press("Enter");
  await page.keyboard.press("End");
  await page.keyboard.press("Enter");
  await page.keyboard.type("Normal text");
  await expect(body.nth(3)).toHaveText("Second title");
  await selectTextOffsets(body.nth(3), 12, 12);
  await page.keyboard.press("Enter");
  await page.keyboard.type("Body text");
  const download = page.waitForEvent("download");
  await page.getByRole("button", { name: "Download", exact: true }).click();
  const bytes = await readFile((await (await download).path())!);
  const saved = (await parseDocx(bytes)).parts.get("word/document.xml")!.content;
  const paragraphs = saved.match(/<w:p\b[^>]*>[\s\S]*?<\/w:p>/g)!;
  expect(paragraphs).toHaveLength(5);
  expect(paragraphs[1]).toContain('w:pStyle w:val="Heading1"');
  expect(paragraphs[2]).toContain("Normal text");
  expect(paragraphs[2]).not.toMatch(/Heading1|<w:b\b|<w:outlineLvl\b|w:sz w:val="44"/);
  expect(paragraphs[4]).toContain('w:pStyle w:val="Body"');
  expect(paragraphs[4]).toContain("Body text");
  expect(paragraphs[4]).toContain("<w:i/>");
  expect(paragraphs[4]).not.toContain("<w:b/>");
});

test("Enter on an empty list item returns to body text without leaving a blank item", async ({ page }) => {
  const numbered = '<w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="3"/></w:numPr></w:pPr>';
  const xml = DOCUMENT_XML.replace(/<w:p>[\s\S]*?<w:sectPr>/,
    [`<w:p>${numbered}<w:r><w:t>Native</w:t></w:r></w:p>`,
      "<w:p><w:r><w:t>1. Ordered</w:t></w:r></w:p>",
      "<w:p><w:r><w:t>• Bullet</w:t></w:r></w:p><w:sectPr>"].join(""));
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "lists.docx", mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: smokeDocx(xml),
  });
  const body = page.locator('[data-docx-page-surface] [data-docx-paragraph-kind="paragraph"]');
  for (const text of ["Native", "Ordered", "Bullet"]) {
    await body.filter({ hasText: text }).first().click();
    await page.keyboard.press("End");
    await page.keyboard.press("Enter");
    await page.keyboard.type("Next");
    await page.keyboard.press("Enter");
    await page.keyboard.press("Enter");
    await page.keyboard.type("Done");
  }
  const download = page.waitForEvent("download");
  await page.getByRole("button", { name: "Download", exact: true }).click();
  const bytes = await readFile((await (await download).path())!);
  const saved = (await parseDocx(bytes)).parts.get("word/document.xml")!.content;
  expect(saved.match(/<w:numPr>/g)).toHaveLength(2);
  expect(saved.match(/<w:p\b/g)).toHaveLength(9);
  expect([...saved.matchAll(/<w:t\b[^>]*>([^<]*)<\/w:t>/g)].map(match => match[1])).toEqual([
    "Native", "Next", "Done", "1. Ordered", "2. Next", "Done", "• Bullet", "• Next", "Done",
  ]);
});

test("keeps typing in the new paragraph after splitting a heading or a table header", async ({ page }) => {
  const heading = '<w:p><w:pPr><w:pStyle w:val="Heading1"/></w:pPr><w:r><w:t>First heading</w:t></w:r></w:p>';
  const table = `<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>
    <w:tr><w:trPr><w:tblHeader/></w:trPr><w:tc><w:p><w:r><w:t>Column label</w:t></w:r></w:p></w:tc></w:tr>
    <w:tr><w:tc><w:p><w:r><w:t>Cell value</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
  const xml = DOCUMENT_XML.replace(/<w:p>[\s\S]*?<w:sectPr>/, `${heading}${table}<w:sectPr>`);
  await page.goto("/");
  const upload = page.locator('input[type="file"][accept*=".doc"]');
  await upload.setInputFiles({
    name: "headings.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: smokeDocx(xml),
  });
  const body = page.locator('[data-docx-page-surface] [data-docx-paragraph-kind="paragraph"]');
  const header = page.locator("[data-docx-page-surface] tr").first().locator("[data-docx-paragraph-host]");
  await expect(body.first()).toHaveText("First heading");
  await selectTextOffsets(body.first(), 6, 6);
  await page.keyboard.press("Enter");
  await page.keyboard.type("new ");
  await expect(body.nth(1)).toContainText("new heading");

  await selectTextOffsets(header.first(), 12, 12);
  await page.keyboard.press("Enter");
  await page.keyboard.type("Second");
  await page.keyboard.press("Shift+Enter");
  await page.keyboard.type("Next");
  await page.evaluate(() => {
    const clipboardData = new DataTransfer();
    clipboardData.setData("text/plain", " line\nLabel");
    document.activeElement!.dispatchEvent(new ClipboardEvent("paste", {
      bubbles: true, cancelable: true, clipboardData,
    }));
  });
  await page.keyboard.press("Enter");
  await page.keyboard.press("Backspace");
  await page.keyboard.type(" two");
  await expect(header.nth(2)).toContainText("Label two");
  const download = page.waitForEvent("download");
  await page.getByRole("button", { name: "Download", exact: true }).click();
  const exported = await (await download).path();
  const bytes = await readFile(exported!);
  await page.reload();
  await upload.setInputFiles({
    name: "reopened.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: bytes,
  });
  await expect(body.nth(1)).toHaveText("new heading");
  const savedXml = (await parseDocx(bytes)).parts.get("word/document.xml")!.content;
  expect(savedXml).toMatch(/>Second<\/w:t>(?:(?!<\/w:p>)[\s\S])*?<w:br\b[^>]*\/>/);
  await expect(header).toHaveCount(3);
  await expect(header.first()).toHaveText("Column label");
  await expect(header.nth(1)).toContainText("Next line");
  await expect(header.nth(2)).toHaveText("Label two");
  await expect(page.locator("[data-docx-page-surface] tr").nth(1)).toHaveText("Cell value");
});

test("keeps continued table paragraphs and following rows in flow", async ({ page }) => {
  const text = "A continued paragraph must keep every visible line inside its table cell. ".repeat(5);
  const paragraphs = Array.from({ length: 12 }, (_, i) => `<w:p><w:pPr><w:jc w:val="both"/><w:ind w:left="360"/><w:spacing w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Verdana" w:hAnsi="Verdana"/><w:sz w:val="21"/></w:rPr><w:t>${i + 1}. ${text}</w:t></w:r></w:p>`).join("");
  const table = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders><w:top w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/><w:left w:val="single" w:sz="4"/><w:right w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="1800"/><w:gridCol w:w="7200"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>Label</w:t></w:r></w:p></w:tc><w:tc>${paragraphs}</w:tc></w:tr><w:tr><w:tc><w:p/></w:tc><w:tc><w:p><w:r><w:t>Following row</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
  const xml = DOCUMENT_XML.replace(/<w:p>[\s\S]*?<w:sectPr>/, `${table}<w:sectPr>`);
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "continued-table.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: Buffer.from(createZip([
      { name: "[Content_Types].xml", content: CONTENT_TYPES_XML },
      { name: "_rels/.rels", content: ROOT_RELATIONSHIPS_XML },
      { name: "word/document.xml", content: xml },
    ])),
  });
  await expect(page.getByText("Following row", { exact: true }).first()).toBeAttached({ timeout: 20_000 });
  await page.evaluate(() => document.fonts.ready);
  await expect.poll(() => page.locator('[data-docx-page-surface]').count()).toBeGreaterThan(1);
  await expect(page.locator('[data-docx-row-sliced="true"]').first()).toBeAttached();
  const collisions = await page.evaluate(() => {
    const issues: string[] = [];
    for (const surface of document.querySelectorAll('[data-docx-page-surface]')) {
      const tables = [...surface.querySelectorAll('table')];
      tables.slice(1).forEach((table, index) => {
        if (tables[index]!.getBoundingClientRect().bottom > table.getBoundingClientRect().top + 1) issues.push("table overlap");
      });
      for (const paragraph of surface.querySelectorAll('td [data-docx-paragraph-host]')) {
        const cellRect = paragraph.closest('td')!.getBoundingClientRect();
        const walker = document.createTreeWalker(paragraph, NodeFilter.SHOW_TEXT);
        while (walker.nextNode()) {
          if (!walker.currentNode.textContent?.trim()) continue;
          const range = document.createRange();
          range.selectNodeContents(walker.currentNode);
          for (const rect of range.getClientRects()) {
            if (rect.width > 0 && rect.height > 0 &&
              (rect.top < cellRect.top - 2 || rect.bottom > cellRect.bottom + 2)) {
              issues.push("cell overflow");
            }
          }
        }
      }
    }
    return issues;
  });
  expect(collisions).toEqual([]);
  const renderedText = await page.locator(
    'td[data-docx-row-index="0"][data-docx-cell-index="1"] [data-docx-paragraph-host]'
  ).allTextContents();
  const expectedText = Array.from({ length: 12 }, (_, i) => `${i + 1}. ${text}`).join("");
  expect(renderedText.join("").replace(/\s+/g, "")).toBe(expectedText.replace(/\s+/g, ""));
});

test("keeps single-line table rows at the text and cell-padding height", async ({ page }) => {
  const row = '<w:tr><w:tc><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="24"/></w:rPr><w:t>Single line</w:t></w:r></w:p></w:tc></w:tr>';
  const table = `<w:tbl><w:tblPr><w:tblW w:w="7200" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar><w:top w:w="60" w:type="dxa"/><w:bottom w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid><w:gridCol w:w="7200"/></w:tblGrid>${row.repeat(40)}</w:tbl>`;
  const xml = DOCUMENT_XML.replace(/<w:p>[\s\S]*?<w:sectPr>/, `${table}<w:sectPr>`);
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "table-row-height.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: Buffer.from(createZip([
      { name: "[Content_Types].xml", content: CONTENT_TYPES_XML },
      { name: "_rels/.rels", content: ROOT_RELATIONSHIPS_XML },
      { name: "word/document.xml", content: xml },
    ])),
  });
  const paragraph = page.locator('td [data-docx-paragraph-host]').first();
  await expect(paragraph).toHaveText("Single line", { timeout: 20_000 });
  await expect.poll(() => paragraph.evaluate(element => {
    const cell = element.closest('td')!;
    const style = getComputedStyle(cell);
    const padding = parseFloat(style.paddingTop) + parseFloat(style.paddingBottom);
    return cell.getBoundingClientRect().height - element.getBoundingClientRect().height - padding;
  })).toBeLessThan(2);
});

test("keeps complete form values visible when switching between editing and read-only", async ({ page }) => {
  const field = '<w:p><w:r><w:t>Value: </w:t></w:r><w:sdt><w:sdtPr><w:id w:val="1"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>Initial field value</w:t></w:r></w:sdtContent></w:sdt></w:p>';
  const xml = DOCUMENT_XML.replace(/<w:p>[\s\S]*?<w:sectPr>/, `${field}<w:sectPr>`);
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "form-value.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: Buffer.from(createZip([
      { name: "[Content_Types].xml", content: CONTENT_TYPES_XML },
      { name: "_rels/.rels", content: ROOT_RELATIONSHIPS_XML },
      { name: "word/document.xml", content: xml },
    ])),
  });
  const input = page.locator('input[data-docx-form-field="true"]').first();
  await expect(input).toHaveValue("Initial field value", { timeout: 20_000 });
  const value = "A revised form value with enough text to exceed a compact input box";
  await input.click();
  await input.fill(value);
  await input.blur();
  await expect(input).toHaveValue(value);
  const toggle = page.getByText("Read only", { exact: true }).locator("..").getByRole("switch");
  await toggle.click();
  await expect(page.locator('input[data-docx-form-field="true"]')).toHaveCount(0);
  await expect(page.locator('span[data-docx-form-field="true"]').first()).toHaveText(value);
  await toggle.click();
  await expect(input).toHaveValue(value);
});

test("loads a generated DOCX and settles on its explicit page geometry", async ({
  page,
}) => {
  await page.goto("/");

  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "fidelity-smoke.docx",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: smokeDocx(),
  });

  await expect(page.getByText("Fidelity smoke page one").first()).toBeVisible({
    timeout: 20_000,
  });
  await expect(page.getByText("Fidelity smoke page two").first()).toBeVisible();

  await page.evaluate(async () => {
    await document.fonts.ready;
  });

  const renderedPages = page.locator("[data-docx-page-index]");
  await expect.poll(() => renderedPages.count()).toBe(2);
  await expect(renderedPages.nth(0)).toContainText("Fidelity smoke page one");
  await expect(renderedPages.nth(1)).toContainText("Fidelity smoke page two");
});

test("opens OpenDocument text view-only with its frames, images and page fields", async ({
  page,
}) => {
  await page.goto("/");

  await page
    .locator('input[type="file"][accept*=".odt"]')
    .setInputFiles(path.join(OPEN_DOCUMENT_FIXTURES, "frames-and-fields.fodt"));

  const surface = page.locator("[data-docx-page-surface='true']").first();
  await expect(surface.getByText("Frames and fields")).toBeVisible({ timeout: 20_000 });

  // Text frames are drawn from their nested content at the frame's size.
  const frames = surface.locator("[data-docx-content-frame]");
  await expect(frames).toHaveCount(2);
  await expect(frames.nth(0)).toContainText("Figure 1: inline frame caption");
  await expect(frames.nth(1)).toContainText("Floating frame text");
  await expect(frames.nth(1).locator("table")).toContainText("Cell B");
  const inlineFrame = (await frames.nth(0).boundingBox())!;
  expect(inlineFrame.width).toBeCloseTo(226.77, 0);
  expect(inlineFrame.height).toBeCloseTo(113.39, 0);

  // The picture inside the frame is decoded from the image node's own bytes.
  const picture = frames.nth(0).locator("img");
  await expect(picture).toHaveAttribute("src", /^data:image\/png;base64,/);
  await expect.poll(() => picture.evaluate((image: HTMLImageElement) => image.naturalWidth)).toBe(1);
  await expect(surface).not.toContainText("Missing image");

  // The footer shows the live page number, not the saved "Page 7 of 9".
  await expect(surface).toContainText("Page 1 of 1");
  await expect(surface).not.toContainText("of 9");

  // View-only: no download, no editing surface, typing changes nothing.
  await expect(page.getByRole("button", { name: "Download" })).toBeDisabled();
  await expect(surface.locator("[contenteditable='true']")).toHaveCount(0);
  await surface.getByText("Last paragraph.").click();
  await page.keyboard.type("XYZ");
  await expect(surface).not.toContainText("XYZ");
  await expect(surface).toContainText("Last paragraph.");
});

test("collapses selection after deleting selected text", async ({
  page,
}) => {
  await page.goto("/");

  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "selection-delete.docx",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: smokeDocx(),
  });

  const paragraph = page
    .locator(
      '[data-docx-paragraph-kind="paragraph"][data-docx-paragraph-node-index="0"]'
    )
    .first();
  await expect(paragraph).toBeVisible({ timeout: 20_000 });
  await expect(paragraph).toContainText("Fidelity smoke page one");

  await selectTextOffsets(paragraph, 9, 15);
  await expect
    .poll(() => page.evaluate(() => window.getSelection()?.toString()))
    .toBe("smoke ");

  await page.keyboard.press("Delete");

  await expect(paragraph).toContainText("Fidelity page one");
  await expect
    .poll(() =>
      page.evaluate(() => {
        const selection = window.getSelection();
        return {
          collapsed: selection?.isCollapsed,
          selectedText: selection?.toString(),
        };
      })
    )
    .toEqual({ collapsed: true, selectedText: "" });
});

test("applies and toggles toolbar styles on each new selection", async ({
  page,
}) => {
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "toolbar-selection.docx",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: smokeDocx(),
  });

  const paragraph = page
    .locator(
      '[data-docx-paragraph-kind="paragraph"][data-docx-paragraph-node-index="0"]'
    )
    .first();
  await expect(paragraph).toContainText("Fidelity smoke page one", {
    timeout: 20_000,
  });

  const rangeState = (start: number, end: number) =>
    page.evaluate(
      ({ start, end }) =>
        (window as any).__DOCX_TEST_HOOKS__.getRangeState({
          start: {
            location: { kind: "paragraph", nodeIndex: 0 },
            offset: start,
          },
          end: { location: { kind: "paragraph", nodeIndex: 0 }, offset: end },
        }),
      { start, end }
    );
  const boldButton = page.getByRole("button", { name: "Bold", exact: true });
  const italicButton = page.getByRole("button", {
    name: "Italic",
    exact: true,
  });

  await selectTextOffsets(paragraph, 0, 8);
  await expect
    .poll(() =>
      page.evaluate(() => {
        const range = (window as any).__DOCX_TEST_HOOKS__.getActionState()
          .activeTextRange;
        return range ? [range.start.offset, range.end.offset] : null;
      })
    )
    .toEqual([0, 8]);
  await boldButton.click();
  await expect
    .poll(async () =>
      (
        await rangeState(0, 8)
      )?.styles.every((style: { bold: boolean | null }) => style.bold === true)
    )
    .toBe(true);

  await selectTextOffsets(paragraph, 9, 14);
  await expect
    .poll(() => page.evaluate(() => window.getSelection()?.toString()))
    .toBe("smoke");
  await expect
    .poll(() =>
      page.evaluate(() => {
        const range = (window as any).__DOCX_TEST_HOOKS__.getActionState()
          .activeTextRange;
        const selectedRunStyle = (
          window as any
        ).__DOCX_TEST_HOOKS__.getActionState().selectedRunStyle;
        return range
          ? {
              start: range.start.offset,
              end: range.end.offset,
              nodeIndex: range.start.location.nodeIndex,
              bold: selectedRunStyle.bold,
            }
          : null;
      })
    )
    .toEqual({ start: 9, end: 14, nodeIndex: 0, bold: null });
  await boldButton.click();
  expect(
    await page.evaluate(() => {
      const hooks = (window as any).__DOCX_TEST_HOOKS__;
      const actionRange = hooks.getActionState().activeTextRange;
      const range = (start: number, end: number) =>
        hooks.getRangeState({
          start: {
            location: { kind: "paragraph", nodeIndex: 0 },
            offset: start,
          },
          end: { location: { kind: "paragraph", nodeIndex: 0 }, offset: end },
        });
      return {
        selectedText: window.getSelection()?.toString(),
        actionRange: actionRange
          ? [actionRange.start.offset, actionRange.end.offset]
          : null,
        firstBold: range(0, 8)?.styles.map((style: any) => style.bold),
        secondBold: range(9, 14)?.styles.map((style: any) => style.bold),
      };
    })
  ).toEqual({
    selectedText: "smoke",
    actionRange: [9, 14],
    firstBold: [true],
    secondBold: [true],
  });
  await expect
    .poll(async () =>
      (
        await rangeState(9, 14)
      )?.styles.map((style: { bold: boolean | null }) => style.bold)
    )
    .toEqual([true]);
  await expect
    .poll(() => page.evaluate(() => window.getSelection()?.toString()))
    .toBe("smoke");

  await boldButton.click();
  await expect
    .poll(async () =>
      (
        await rangeState(9, 14)
      )?.styles.every((style: { bold: boolean | null }) => style.bold === false)
    )
    .toBe(true);

  await italicButton.click();
  await expect
    .poll(async () =>
      (
        await rangeState(9, 14)
      )?.styles.every(
        (style: { italic: boolean | null }) => style.italic === true
      )
    )
    .toBe(true);
  await italicButton.click();
  await expect
    .poll(async () =>
      (
        await rangeState(9, 14)
      )?.styles.every(
        (style: { italic: boolean | null }) => style.italic === false
      )
    )
    .toBe(true);

  await expect
    .poll(async () =>
      (
        await rangeState(0, 8)
      )?.styles.every((style: { bold: boolean | null }) => style.bold === true)
    )
    .toBe(true);
});

const VERTICAL_SELECTION_CONTENT_TYPES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
  <Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>`;

const VERTICAL_SELECTION_DOCUMENT_RELATIONSHIPS_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>`;

const VERTICAL_SELECTION_STYLES_XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
  <w:style w:type="paragraph" w:styleId="Heading2">
    <w:name w:val="heading 2"/>
    <w:basedOn w:val="Normal"/>
    <w:next w:val="Normal"/>
    <w:pPr><w:spacing w:before="240" w:after="120"/></w:pPr>
    <w:rPr><w:b/><w:sz w:val="28"/></w:rPr>
  </w:style>
</w:styles>`;

function verticalSelectionDocx(): Buffer {
  const paragraph = (text: string, style?: string) =>
    `<w:p>${
      style ? `<w:pPr><w:pStyle w:val="${style}"/></w:pPr>` : ""
    }<w:r><w:t>${text}</w:t></w:r></w:p>`;
  const documentXml = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
  <w:body>
    ${paragraph("Section heading", "Heading2")}
    ${paragraph("Alpha paragraph")}
    ${paragraph("Bravo paragraph")}
    ${paragraph("Charlie paragraph")}
    ${paragraph("Delta paragraph")}
    <w:sectPr>
      <w:pgSz w:w="12240" w:h="15840"/>
      <w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>
    </w:sectPr>
  </w:body>
</w:document>`;
  return Buffer.from(
    createZip([
      {
        name: "[Content_Types].xml",
        content: VERTICAL_SELECTION_CONTENT_TYPES_XML,
      },
      { name: "_rels/.rels", content: ROOT_RELATIONSHIPS_XML },
      {
        name: "word/_rels/document.xml.rels",
        content: VERTICAL_SELECTION_DOCUMENT_RELATIONSHIPS_XML,
      },
      { name: "word/styles.xml", content: VERTICAL_SELECTION_STYLES_XML },
      { name: "word/document.xml", content: documentXml },
    ])
  );
}

test("extends the selection across paragraphs with Shift+ArrowUp/Down", async ({
  page,
}) => {
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "vertical-selection.docx",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: verticalSelectionDocx(),
  });

  const paragraph = (nodeIndex: number) =>
    page
      .locator(
        `[data-docx-paragraph-kind="paragraph"][data-docx-paragraph-node-index="${nodeIndex}"]`
      )
      .first();
  await expect(paragraph(4)).toContainText("Delta paragraph", {
    timeout: 20_000,
  });
  const activeRange = () =>
    page.evaluate(() => {
      const range = (window as any).__DOCX_TEST_HOOKS__.getActionState()
        .activeTextRange;
      return range
        ? [
            range.start.location.nodeIndex,
            range.start.offset,
            range.end.location.nodeIndex,
            range.end.offset,
          ]
        : null;
    });

  // Regular paragraphs: each press moves one paragraph, in both directions.
  await selectTextOffsets(paragraph(1), 0, 0);
  await page.keyboard.press("Shift+ArrowDown");
  await expect.poll(activeRange).toEqual([1, 0, 2, 0]);
  await page.keyboard.press("Shift+ArrowDown");
  await expect.poll(activeRange).toEqual([1, 0, 3, 0]);
  await page.keyboard.press("Shift+ArrowUp");
  await expect.poll(activeRange).toEqual([1, 0, 2, 0]);
  await page.keyboard.press("Backspace");
  await expect.poll(() => paragraph(1).evaluate((element) => {
    const content = element.cloneNode(true) as HTMLElement;
    content.querySelectorAll("textarea").forEach((input) => input.remove());
    return content.textContent;
  })).toBe("Bravo paragraph");

  // From a heading on the wrapped-paragraph route: the textarea takes the
  // first step into the next paragraph, and the next press keeps extending.
  await expect(
    paragraph(0).locator('[data-docx-wrapped-paragraph-root="true"]')
  ).toHaveCount(1);
  await selectTextOffsets(paragraph(0), 0, 0);
  await page.keyboard.press("Shift+ArrowDown");
  await expect.poll(activeRange).toEqual([0, 0, 1, 0]);
  await page.keyboard.press("Shift+ArrowDown");
  await expect.poll(activeRange).toEqual([0, 0, 2, 0]);
});

test("clicking a compact table cell places the caret without resizing rows", async ({
  page,
}) => {
  const run = (text: string) =>
    `<w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const cell = (width: number, text: string) =>
    `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:jc w:val="both"/></w:pPr>${run(
      text
    )}</w:p></w:tc>`;
  const row = (label: string, value: string) =>
    `<w:tr>${cell(2800, label)}${cell(6200, value)}</w:tr>`;
  const border = (side: string) =>
    `<w:${side} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`;
  const table = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblBorders>${[
    "top",
    "left",
    "bottom",
    "right",
    "insideH",
    "insideV",
  ]
    .map(border)
    .join(
      ""
    )}</w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2800"/><w:gridCol w:w="6200"/></w:tblGrid>${row(
    "Process",
    "1/2026"
  )}${row("Method", "Electronic auction")}${row(
    "Subject",
    "Purchase of notebooks for the computer labs of the municipal schools and the libraries."
  )}${row("Agency", "Education")}</w:tbl>`;
  const xml = DOCUMENT_XML.replace(
    /<w:p>[\s\S]*?<w:sectPr>/,
    `<w:p>${run("Paragraph above the table")}</w:p>${table}<w:sectPr>`
  );
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "compact-table.docx",
    mimeType:
      "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: Buffer.from(
      createZip([
        { name: "[Content_Types].xml", content: CONTENT_TYPES_XML },
        { name: "_rels/.rels", content: ROOT_RELATIONSHIPS_XML },
        { name: "word/document.xml", content: xml },
      ])
    ),
  });

  const subject = page
    .locator("[data-docx-page-index] td span", { hasText: /^Purchase/ })
    .first();
  await expect(subject).toBeVisible({ timeout: 20_000 });
  const rowHeights = () =>
    page.evaluate(() =>
      Array.from(document.querySelectorAll("[data-docx-page-index] tr")).map(
        (row) => Math.round(row.getBoundingClientRect().height)
      )
    );

  // The first click activates the table and shows its resize handles.
  await subject.click();
  const editingCell = page
    .locator("[data-docx-cell-key][contenteditable='true']")
    .filter({ hasText: /^Purchase/ });
  await expect(editingCell).toBeVisible();
  const heightsBefore = await rowHeights();
  expect(heightsBefore[0]).toBeLessThan(24);

  // A second click at the end of the wrapped cell's last line lands near the
  // row border, where a row resize handle can be.
  const clickLineEnd = async () => {
    const lineEnd = await editingCell.evaluate((element) => {
      const range = document.createRange();
      range.selectNodeContents(element);
      const lines = Array.from(range.getClientRects()).filter(
        (rect) => rect.width > 0
      );
      const last = lines[lines.length - 1];
      return { x: last.right - 1, y: last.top + last.height / 2 };
    });
    await page.mouse.click(lineEnd.x, lineEnd.y);
  };
  await clickLineEnd();
  await page.keyboard.type(" X");

  await expect(editingCell).toHaveText(
    "Purchase of notebooks for the computer labs of the municipal schools and the libraries. X"
  );
  expect(await rowHeights()).toEqual(heightsBefore);

  const firstRow = await page
    .locator("[data-docx-page-index] tr")
    .first()
    .boundingBox();
  if (!firstRow) {
    throw new Error("Expected the first table row to be rendered");
  }
  const borderY = firstRow.y + firstRow.height;
  // Hover a row border until its resize handle is under the pointer.
  const hoverRowBorder = async (x: number, y: number) => {
    await page.mouse.move(x, y);
    await expect
      .poll(() =>
        page.evaluate(
          (point) => {
            const element = document.elementFromPoint(point.x, point.y);
            return element ? getComputedStyle(element).cursor : null;
          },
          { x, y }
        )
      )
      .toBe("row-resize");
  };

  // A click on the row border without dragging leaves the rows as they are,
  // and doesn't pin their current heights: the wrapped row still shrinks when
  // its text gets shorter.
  await hoverRowBorder(firstRow.x + 40, borderY);
  await page.mouse.down();
  await page.mouse.up();
  expect(await rowHeights()).toEqual(heightsBefore);
  await clickLineEnd();
  await page.keyboard.type(" Y");
  for (let index = 0; index < 60; index += 1) {
    await page.keyboard.press("Backspace");
  }
  await expect(editingCell).toHaveText("Purchase of notebooks for the c");
  await expect.poll(async () => (await rowHeights())[2]).toBe(heightsBefore[0]);
  const heightsAfterEdit = await rowHeights();

  // Dragging the border under a short row up doesn't grow it.
  const secondRow = await page
    .locator("[data-docx-page-index] tr")
    .nth(1)
    .boundingBox();
  if (!secondRow) {
    throw new Error("Expected the second table row to be rendered");
  }
  const secondBorderY = secondRow.y + secondRow.height;
  await hoverRowBorder(secondRow.x + 40, secondBorderY);
  await page.mouse.down();
  await page.mouse.move(secondRow.x + 40, secondBorderY - 3);
  await page.mouse.move(secondRow.x + 40, secondBorderY - 6);
  await page.mouse.up();
  // Let the committed heights render before measuring.
  await page.evaluate(
    () =>
      new Promise((resolve) =>
        requestAnimationFrame(() => requestAnimationFrame(resolve))
      )
  );
  expect((await rowHeights())[1]).toBe(heightsAfterEdit[1]);

  // Dragging the border under the first row resizes that row and only it.
  await hoverRowBorder(firstRow.x + 40, borderY);
  await page.mouse.down();
  await page.mouse.move(firstRow.x + 40, borderY + 10);
  await page.mouse.move(firstRow.x + 40, borderY + 20);
  await page.mouse.up();
  await expect
    .poll(async () => (await rowHeights())[0])
    .toBeGreaterThanOrEqual(heightsBefore[0] + 15);
  expect((await rowHeights()).slice(1)).toEqual(heightsAfterEdit.slice(1));
});

function tableWithInlineDrawings(
  rowData: [number, string][] = [[50, "Row 1"], [50, "Row 2"], [50, "Row 3"]]
): Buffer {
  const drawing = "http://schemas.openxmlformats.org/drawingml/2006";
  const rel = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const inline = (id: number, type: string, content: string) =>
    `<w:p><w:r><w:drawing><wp:inline><wp:extent cx="3429000" cy="1714500"/><wp:docPr id="${id}" name="${type}"/>
     <a:graphic><a:graphicData uri="${drawing}/${type}">${content}</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
  const chart = inline(1, "chart", '<c:chart r:id="rId1"/>');
  const image = inline(2, "picture", `<pic:pic><pic:nvPicPr><pic:cNvPr id="2" name="picture"/><pic:cNvPicPr/></pic:nvPicPr>
    <pic:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>
    <pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="3429000" cy="1714500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>`);
  const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  const rows = rowData.map(([height, text]) =>
    `<w:tr><w:trPr><w:trHeight w:val="${height * 15}" w:hRule="atLeast"/></w:trPr><w:tc>${p(text)}</w:tc></w:tr>`
  ).join("");
  const xml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="${rel}"
      xmlns:wp="${drawing}/wordprocessingDrawing" xmlns:a="${drawing}/main" xmlns:c="${drawing}/chart" xmlns:pic="${drawing}/picture">
    <w:body><w:tbl><w:tblPr><w:tblW w:w="7200" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
      <w:tblGrid><w:gridCol w:w="7200"/></w:tblGrid>${rows}</w:tbl>
    ${p("Summary")}${chart}${p("Illustration")}${image}${p("Conclusion")}
    <w:sectPr><w:pgSz w:w="9000" w:h="10800"/><w:pgMar w:top="600" w:right="600" w:bottom="600" w:left="600" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr></w:body></w:document>`;
  return Buffer.from(createZip([
    { name: "[Content_Types].xml", content: CONTENT_TYPES_XML.replace("</Types>", `<Default Extension="png" ContentType="image/png"/>
      <Override PartName="/word/charts/chart1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/></Types>`) },
    { name: "_rels/.rels", content: ROOT_RELATIONSHIPS_XML },
    { name: "docProps/app.xml", content: '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Pages>1</Pages></Properties>' },
    { name: "word/document.xml", content: xml },
    { name: "word/_rels/document.xml.rels", content: `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
      <Relationship Id="rId1" Type="${rel}/chart" Target="charts/chart1.xml"/><Relationship Id="rId2" Type="${rel}/image" Target="media/picture.png"/></Relationships>` },
    { name: "word/charts/chart1.xml", content: `<c:chartSpace xmlns:c="${drawing}/chart"><c:chart><c:plotArea><c:pieChart>
      <c:ser><c:idx val="0"/><c:order val="0"/><c:val><c:numLit><c:ptCount val="2"/><c:pt idx="0"><c:v>2</c:v></c:pt><c:pt idx="1"><c:v>5</c:v></c:pt></c:numLit></c:val></c:ser>
    </c:pieChart></c:plotArea></c:chart></c:chartSpace>` },
    { name: "word/media/picture.png", content: Buffer.from("iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=", "base64") },
  ]));
}

for (const [handle, zoom] of [["row", 1], ["corner", 1.25]] as const) {
  test(`repaginates text and inline drawings when dragging a table ${handle}`, async ({ page }) => {
    await page.goto("/");
    await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
      name: "table-flow.docx",
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: tableWithInlineDrawings(),
    });
    const table = page.locator("[data-docx-page-body] table").first();
    await expect(table).toBeVisible({ timeout: 20_000 });
    if (zoom !== 1) {
      await page.getByRole("combobox", { name: "Zoom", exact: true }).click();
      await page.getByRole("option", { name: "125%", exact: true }).click();
      await expect(page.locator("[data-docx-editor-root]")).toHaveAttribute("data-docx-resolved-zoom", "125");
    }
    const layout = () => page.locator("[data-docx-page-wrapper]").evaluateAll((pages, scale) =>
      pages.map((wrapper) => {
        const sheet = wrapper.querySelector("[data-docx-page-surface]")!.getBoundingClientRect();
        return Array.from(wrapper.querySelectorAll<HTMLElement>(
          "[data-docx-page-body] [data-docx-paragraph-kind=paragraph], [data-docx-page-body] tr"
        ), (block) => {
          const image = block.querySelector("[data-docx-image-location]");
          const rect = (image ?? block).getBoundingClientRect();
          if (rect.top < sheet.top + 39 * scale || rect.bottom > sheet.bottom - 39 * scale) return "overflow";
          return image ? Math.round(rect.height / scale) : block.innerText.trim();
        });
      }), zoom);
    const rows = ["Row 1", "Row 2", "Row 3"];
    const body = ["Summary", 180, "Illustration", 180, "Conclusion"];
    await expect.poll(layout).toEqual([[...rows, ...body]]);
    await table.locator("td").first().click();
    const drag = async (delta: number) => {
      const grip = page.locator(`[data-docx-table-resize-handle="${handle}"]`).first();
      const box = (await grip.boundingBox())!;
      const x = box.x + box.width / 2;
      const y = box.y + box.height / 2;
      await page.mouse.move(x, y);
      await page.mouse.down();
      await page.mouse.move(x, y + delta * zoom, { steps: 3 });
    };
    let height = 150;
    for (const [target, split] of [[340, 3], [500, 1], [630, 0], [150, 5]]) {
      await drag(target - height);
      height = target;
      const expected = [[...rows, ...body.slice(0, split)]];
      if (split < body.length) expected.push(body.slice(split));
      await expect.poll(layout).toEqual(expected);
      await page.mouse.up();
      await expect.poll(layout).toEqual(expected);
      expect(Math.abs((await table.boundingBox())!.height / zoom - height)).toBeLessThan(2);
    }
    await drag(handle === "row" ? 560 : 620);
    await page.mouse.up();
    await expect.poll(layout).toEqual(handle === "row"
      ? [rows.slice(0, 1), [...rows.slice(1), ...body]]
      : [rows.slice(0, 2), [rows[2], ...body.slice(0, 3)], body.slice(3)]);
  });
}

for (const scenario of ["fractional zoom", "wrapped text"] as const) {
  test(`keeps table resizing stable across a page break with ${scenario}`, async ({ page }) => {
    const errors: Error[] = [];
    page.on("pageerror", error => errors.push(error));
    const wrap = scenario === "wrapped text";
    if (!wrap) await page.setViewportSize({ width: 998, height: 1600 });
    await page.goto("/");
    await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
      name: "table-flow.docx",
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: wrap ? tableWithInlineDrawings([
        [150, "Row 1"], [150, "Row 2"],
        [50, "End of the row with wrapping words that need significant space. ".repeat(6)],
      ]) : tableWithInlineDrawings(),
    });
    const rows = page.locator('[data-docx-page-body] tr[data-docx-row-index="2"]');
    await expect(rows).toHaveCount(1, { timeout: 20_000 });
    if (!wrap) {
      await page.getByRole("combobox", { name: "Zoom", exact: true }).click();
      await page.getByRole("option", { name: "Fit width", exact: true }).click();
    }
    await page.locator("[data-docx-page-body] td").first().click();
    const grip = page.locator('[data-docx-table-resize-handle="corner"]').first();
    const box = (await grip.boundingBox())!;
    const x = box.x + box.width / 2;
    const y = box.y + box.height / 2;
    const scale = Number(await page.locator("[data-docx-editor-root]").getAttribute("data-docx-resolved-zoom")) / 100;
    if (!wrap) expect(Number.isInteger(scale)).toBe(false);
    await page.mouse.move(x, y);
    await page.mouse.down();
    const movePastBreak = () => page.mouse.move(x - (wrap ? 355 : 0), y + (wrap ? 100 : 570 * scale));
    const rowPages = () => rows.evaluateAll(elements => elements.map(row =>
      row.closest("[data-docx-page-wrapper]")?.getAttribute("data-docx-page-index")));
    await movePastBreak();
    await expect.poll(rowPages).toEqual(wrap ? ["0", "1"] : ["1"]);
    await page.mouse.move(x, y);
    await expect.poll(rowPages).toEqual(["0"]);
    await movePastBreak();
    await page.mouse.up();
    await expect.poll(rowPages).toEqual(wrap ? ["0", "1"] : ["1"]);
    await expect(page.locator("[data-docx-page-body] [data-docx-image-location]")).toHaveCount(2);
    await expect(page.getByText("Conclusion", { exact: true })).toBeVisible();
    expect(errors).toEqual([]);
  });
}

test("repaginates following text as a narrower column wraps", async ({ page }) => {
  const words = "Text that wraps across multiple lines in a narrow column. ".repeat(5);
  const body = `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>
    <w:tblGrid><w:gridCol w:w="7200"/><w:gridCol w:w="1800"/></w:tblGrid>
    <w:tr><w:tc><w:p><w:r><w:t>${words}</w:t></w:r></w:p></w:tc><w:tc><w:p/></w:tc></w:tr></w:tbl>
    ${Array.from({ length: 12 }, (_, i) => `<w:p><w:r><w:t>Line ${i + 1}</w:t></w:r></w:p>`).join("")}`;
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "column-flow.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: smokeDocx(DOCUMENT_XML.replace(/<w:p>[\s\S]*?<w:sectPr>/, body + "<w:sectPr>").replace('w:h="15840"', 'w:h="9600"')),
  });
  const pages = page.locator("[data-docx-page-wrapper]");
  await expect(pages.first().getByText("Line 12", { exact: true })).toBeVisible();
  await pages.first().locator("td").first().click();
  for (const [delta, target] of [[-370, 1], [370, 0]]) {
    const grip = page.locator('[data-docx-table-resize-handle="column"]').first();
    const box = (await grip.boundingBox())!;
    const x = box.x + box.width / 2;
    await page.mouse.move(x, box.y + 10);
    await page.mouse.down();
    await page.mouse.move(x + delta, box.y + 10, { steps: 3 });
    await page.mouse.up();
    await expect(pages.nth(target).getByText("Line 12", { exact: true })).toBeVisible();
    await expect(pages).toHaveCount(target + 1);
  }
});

test("keeps row handles on rendered borders in a virtualized large table document", async ({ page }) => {
  await page.addInitScript(() => {
    Object.defineProperty(navigator, "webdriver", { get: () => false });
  });
  const cell = (text: string, merge?: string) =>
    `<w:tc><w:tcPr><w:tcW w:w="800" w:type="dxa"/>${merge === undefined ? "" : `<w:vMerge w:val="${merge}"/>`}</w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial"/><w:sz w:val="20"/></w:rPr>${text.split("\n").map(line => `<w:t>${line}</w:t>`).join("<w:br/>")}</w:r></w:p></w:tc>`;
  const table = (rows: string[], columns: number) =>
    `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/><w:tblBorders>${["top", "left", "bottom", "right", "insideH", "insideV"].map(side => `<w:${side} w:val="single" w:sz="4"/>`).join("")}</w:tblBorders></w:tblPr><w:tblGrid>${'<w:gridCol w:w="800"/>'.repeat(columns)}</w:tblGrid>${rows.join("")}</w:tbl>`;
  const headers = Array.from({ length: 3 }, (_, row) =>
    `<w:tr><w:trPr><w:tblHeader/></w:trPr>${Array.from({ length: 11 }, (_, column) =>
      cell(column < 2 && row > 0 ? "" : `H${row + 1}.${column + 1}`, column < 2 ? row === 0 ? "restart" : "continue" : undefined)
    ).join("")}</w:tr>`
  );
  const body = Array.from({ length: 5 }, (_, row) =>
    `<w:tr>${Array.from({ length: 11 }, (_, column) =>
      cell(column === 2 ? `Row ${row + 1}\nTwo\nThree\nFour` : `${row + 1}.${column + 1}`)
    ).join("")}</w:tr>`
  );
  const extra = Array.from({ length: 44 }, (_, row) =>
    `<w:tr>${Array.from({ length: 4 }, (_, column) => cell(`${row + 1}.${column + 1}`)).join("")}</w:tr>`
  );
  const xml = DOCUMENT_XML.replace(/<w:p>[\s\S]*?<w:sectPr>/,
    `${table([...headers, ...body], 11)}<w:p><w:r><w:br w:type="page"/></w:r></w:p>${table(extra, 4)}<w:sectPr>`);
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "large-tables.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: Buffer.from(createZip([
      { name: "[Content_Types].xml", content: CONTENT_TYPES_XML },
      { name: "_rels/.rels", content: ROOT_RELATIONSHIPS_XML },
      { name: "word/document.xml", content: xml },
    ])),
  });
  const target = page.locator("[data-docx-page-index] table").filter({ hasText: "Row 1" }).first();
  await expect(target).toBeVisible({ timeout: 20_000 });
  await target.getByText("Row 1", { exact: true }).click();
  const geometry = () => target.evaluate(table => {
    const rows = Array.from((table as HTMLTableElement).rows, row => {
      const rect = row.getBoundingClientRect();
      return { bottom: rect.bottom, height: rect.height };
    });
    const handles = Array.from(table.parentElement!.querySelectorAll<HTMLElement>("[data-docx-row-resize-handle]"), handle => {
      const rect = handle.getBoundingClientRect();
      return { x: rect.left + 20, y: rect.top + rect.height / 2 };
    });
    return { rows, handles, errors: handles.map((handle, index) => Math.abs(handle.y - rows[index]!.bottom)) };
  });
  const expectAligned = async () => {
    await expect.poll(async () => (await geometry()).handles.length).toBe(7);
    await expect.poll(async () => Math.max(...(await geometry()).errors)).toBeLessThan(0.75);
  };
  await expectAligned();
  const box = (await target.boundingBox())!;
  await page.mouse.move(box.x + 20, box.y + 96.5);
  expect(await page.evaluate(({ x, y }) => getComputedStyle(document.elementFromPoint(x, y)!).cursor,
    { x: box.x + 20, y: box.y + 96.5 })).not.toBe("row-resize");

  const beforeEdit = await geometry();
  await target.locator("td").filter({ hasText: "Row 2" }).click();
  const editingCell = target.getByRole("textbox", { name: "Wrapped paragraph text" });
  await editingCell.fill("Expanded content that wraps across many additional lines in this narrow table column.");
  await expect.poll(async () => (await geometry()).rows[4]!.height).toBeGreaterThan(beforeEdit.rows[4]!.height + 20);
  await expectAligned();

  await page.getByRole("combobox", { name: "Zoom", exact: true }).click();
  await page.getByRole("option", { name: "125%", exact: true }).click();
  await expect(page.locator("[data-docx-editor-root]")).toHaveAttribute("data-docx-resolved-zoom", "125");
  await expectAligned();
  const beforeDrag = await geometry();
  const handle = beforeDrag.handles[3]!;
  await page.mouse.move(handle.x, handle.y);
  await page.mouse.down();
  await page.mouse.move(handle.x, handle.y + 24, { steps: 3 });
  await page.mouse.up();
  await expect.poll(async () => (await geometry()).rows[3]!.height).toBeGreaterThan(beforeDrag.rows[3]!.height + 20);
  expect((await geometry()).rows[3]!.height).toBeLessThan(beforeDrag.rows[3]!.height + 28);
  await expectAligned();
});

function docxWithCompatibilityMode(documentXml: string, compatibilityMode: number): Buffer {
  const settings = `<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">
    <w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="${compatibilityMode}"/></w:compat>
    </w:settings>`;
  return Buffer.from(createZip([
    { name: "[Content_Types].xml", content: CONTENT_TYPES_XML.replace("</Types>", '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>') },
    { name: "_rels/.rels", content: ROOT_RELATIONSHIPS_XML },
    { name: "word/document.xml", content: documentXml },
    { name: "word/_rels/document.xml.rels", content: '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>' },
    { name: "word/settings.xml", content: settings },
  ]));
}

function justifiedColumnsDocx(compatibilityMode: number): Buffer {
  const drawing = `<w:drawing><wp:anchor simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">
    <wp:simplePos x="0" y="0"/>
    <wp:positionH relativeFrom="column"><wp:posOffset>0</wp:posOffset></wp:positionH>
    <wp:positionV relativeFrom="paragraph"><wp:posOffset>300000</wp:posOffset></wp:positionV>
    <wp:extent cx="1200000" cy="0"/><wp:wrapNone/><wp:docPr id="1" name="Rule"/>
    <a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
      <wps:wsp><wps:cNvCnPr/><wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="1200000" cy="0"/></a:xfrm>
      <a:prstGeom prst="line"><a:avLst/></a:prstGeom><a:ln w="12700"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln>
      </wps:spPr><wps:bodyPr/></wps:wsp>
    </a:graphicData></a:graphic>
  </wp:anchor></w:drawing>`;
  const xml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"
    xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape">
    <w:body><w:p><w:pPr><w:jc w:val="both"/></w:pPr>
    <w:r><w:t>Left column</w:t><w:br w:type="column"/></w:r>
    <w:r>${drawing}</w:r><w:r><w:t>Right column</w:t></w:r></w:p>
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:left="1440" w:right="1440" w:top="1440" w:bottom="1440"/>
    <w:cols w:num="2" w:space="720"/></w:sectPr></w:body></w:document>`;
  return docxWithCompatibilityMode(xml, compatibilityMode);
}

for (const compatibilityMode of [14, 15]) {
  test(`flows a justified paragraph and its floating drawing through an explicit column break in mode ${compatibilityMode}`, async ({ page }) => {
    await page.goto("/");
    await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
      name: "columns.docx",
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: justifiedColumnsDocx(compatibilityMode),
    });
    const paragraph = page.locator("[data-docx-paragraph-host]").filter({ hasText: "Right column" }).first();
    await expect(paragraph).toBeVisible();
    const left = await paragraph.getByText("Left column", { exact: true }).boundingBox();
    const right = await paragraph.getByText("Right column", { exact: true }).boundingBox();
    const rule = await paragraph.locator("[data-docx-image-location]").first().boundingBox();
    expect(right!.y).toBeCloseTo(left!.y, 0);
    const firstColumnWidth = await paragraph.getByText("Left column", { exact: true })
      .evaluate(el => el.parentElement!.getBoundingClientRect().width);
    if (compatibilityMode === 14) {
      expect(left!.width).toBeCloseTo(firstColumnWidth, 0);
    } else {
      expect(left!.width).toBeLessThan(firstColumnWidth / 2);
    }
    expect(right!.width).toBeLessThan(firstColumnWidth / 2);
    expect(right!.x).toBeGreaterThan(left!.x + firstColumnWidth);
    expect(rule!.x).toBeCloseTo(right!.x, 0);
    expect(rule!.y).toBeGreaterThan(right!.y);
    await page.mouse.click(right!.x + right!.width - 1, right!.y + right!.height / 2);
    await page.keyboard.type(" edited");
    await expect(paragraph.getByText("Right column edited", { exact: true })).toBeVisible();
  });
}

for (const compatibilityMode of [14, 15]) {
  test(`keeps justified text before a trailing page break at its natural width in mode ${compatibilityMode}`, async ({ page }) => {
    const xml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
      <w:p><w:pPr><w:jc w:val="both"/></w:pPr>
      <w:hyperlink w:anchor="appendix" w:history="1"><w:r><w:t>Short entry</w:t></w:r></w:hyperlink>
      <w:r><w:br w:type="page"/></w:r></w:p>
      <w:p><w:pPr><w:jc w:val="both"/></w:pPr><w:bookmarkStart w:id="0" w:name="appendix"/><w:bookmarkEnd w:id="0"/>
      <w:r><w:t>Before break</w:t><w:br/><w:t>After break</w:t></w:r></w:p>
      <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:left="1440" w:right="1440" w:top="1440" w:bottom="1440"/></w:sectPr>
      </w:body></w:document>`;
    await page.goto("/");
    await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
      name: "trailing-page-break.docx",
      mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
      buffer: docxWithCompatibilityMode(xml, compatibilityMode),
    });
    const entry = page.getByText("Short entry", { exact: true }).first();
    const lineBeforeSoftBreak = page.getByText("Before break", { exact: true }).first();
    const hostGeometry = (target: Locator) => target.evaluate(el => ({
      width: el.closest("[data-docx-paragraph-host]")!.getBoundingClientRect().width,
      pageIndex: el.closest("[data-docx-page-wrapper]")!.getAttribute("data-docx-page-index"),
    }));
    const expectWordSpacing = async () => {
      await expect(lineBeforeSoftBreak).toBeVisible();
      const entryHost = await hostGeometry(entry);
      const softBreakHost = await hostGeometry(lineBeforeSoftBreak);
      expect((await entry.boundingBox())!.width).toBeLessThan(entryHost.width / 2);
      expect((await lineBeforeSoftBreak.boundingBox())!.width).toBeCloseTo(softBreakHost.width, 0);
      expect(entryHost.pageIndex).toBe("0");
      expect(softBreakHost.pageIndex).toBe("1");
    };
    await expectWordSpacing();
    await page.getByText("Read only", { exact: true }).locator("..").getByRole("switch").click();
    await expect(page.getByText("Read-only", { exact: true }).first()).toBeVisible();
    await expectWordSpacing();
  });
}

test("keeps the last line after a manual line break in a justified paragraph at its natural width", async ({ page }) => {
  const justified = (content: string, indent = "") =>
    `<w:p><w:pPr><w:jc w:val="both"/>${indent}</w:pPr>${content}</w:p>`;
  const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const lineBreak = `<w:r><w:br/></w:r>`;
  const xml = `<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>
    ${justified(run("Separate first") + lineBreak + run("Separate second"))}
    ${justified(run("Hanging first") + lineBreak + run("Hanging second"), '<w:ind w:left="720" w:hanging="360"/>')}
    ${justified(run("Wrapped first") + lineBreak + run(`${"Wrapped tail text that fills whole lines. ".repeat(6)}Wrapped end`))}
    ${justified(run("Paged first") + lineBreak + run("Paged second") + '<w:r><w:br w:type="page"/></w:r>')}
    ${justified(run("Next page"))}
    <w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:left="1440" w:right="1440" w:top="1440" w:bottom="1440"/></w:sectPr>
    </w:body></w:document>`;
  await page.goto("/");
  await page.locator('input[type="file"][accept*=".doc"]').setInputFiles({
    name: "line-break-tail.docx",
    mimeType: "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
    buffer: docxWithCompatibilityMode(xml, 15),
  });
  // Each visual line of a paragraph as its offset from the paragraph box and its ink width,
  // plus the width the last line has with justification turned off (its natural width).
  const paragraphLines = (text: string) => page.locator("[data-docx-paragraph-host]").filter({ hasText: text }).first()
    .evaluate(host => {
      const measureLines = (root: Element) => {
        const box = root.getBoundingClientRect();
        const lines = new Map<number, { left: number; right: number }>();
        const walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT);
        for (let node = walker.nextNode(); node; node = walker.nextNode()) {
          const range = document.createRange();
          range.selectNodeContents(node);
          for (const rect of range.getClientRects()) {
            if (rect.width <= 0) continue;
            const key = Math.round(rect.top / 6);
            const line = lines.get(key);
            lines.set(key, { left: Math.min(line?.left ?? rect.left, rect.left), right: Math.max(line?.right ?? rect.right, rect.right) });
          }
        }
        return [...lines.entries()].sort(([a], [b]) => a - b)
          .map(([, line]) => ({ left: line.left - box.left, width: line.right - line.left }));
      };
      // Justification moves words within a line but never changes where lines wrap.
      const unjustified = host.cloneNode(true) as HTMLElement;
      unjustified.style.textAlign = "left";
      unjustified.style.textAlignLast = "auto";
      unjustified.style.position = "absolute";
      unjustified.style.visibility = "hidden";
      unjustified.style.width = `${host.getBoundingClientRect().width}px`;
      host.parentElement!.appendChild(unjustified);
      const naturalLines = measureLines(unjustified);
      unjustified.remove();
      return {
        width: host.getBoundingClientRect().width,
        pageIndex: host.closest("[data-docx-page-wrapper]")!.getAttribute("data-docx-page-index"),
        lines: measureLines(host),
        naturalLastLineWidth: naturalLines.at(-1)?.width ?? 0,
      };
    });
  const expectWordSpacing = async () => {
    await expect(page.getByText("Next page", { exact: true }).first()).toBeVisible();
    for (const text of ["Separate first", "Hanging first", "Paged first"]) {
      const paragraph = await paragraphLines(text);
      expect(paragraph.lines).toHaveLength(2);
      expect(paragraph.lines[0].left + paragraph.lines[0].width).toBeCloseTo(paragraph.width, 0);
      expect(paragraph.lines[1].left).toBeCloseTo(0, 0);
      expect(paragraph.lines[1].width).toBeCloseTo(paragraph.naturalLastLineWidth, 0);
      expect(paragraph.lines[1].width).toBeLessThan(paragraph.width / 2);
    }
    expect((await paragraphLines("Hanging first")).lines[0].left).toBeCloseTo(-24, 0);
    const wrapped = await paragraphLines("Wrapped first");
    expect(wrapped.lines.length).toBeGreaterThan(3);
    wrapped.lines.slice(0, -1).forEach(line => expect(line.width).toBeGreaterThan(wrapped.width * 0.95));
    expect(wrapped.lines.at(-1)!.width).toBeCloseTo(wrapped.naturalLastLineWidth, 0);
    expect(wrapped.naturalLastLineWidth).toBeLessThan(wrapped.width - 20);
    expect((await paragraphLines("Paged first")).pageIndex).toBe("0");
    expect((await paragraphLines("Next page")).pageIndex).toBe("1");
  };
  await expectWordSpacing();
  const tail = await page.getByText("Separate second", { exact: true }).first().boundingBox();
  await page.mouse.click(tail!.x + tail!.width / 2, tail!.y + tail!.height / 2);
  await page.keyboard.type("edited");
  await expect(page.locator("[data-docx-paragraph-host]").filter({ hasText: "Separate first" }).first())
    .toHaveText(/^Separate firstSepar\w*edited\w* second$/);
  await expectWordSpacing();
  await page.getByText("Read only", { exact: true }).locator("..").getByRole("switch").click();
  await expect(page.getByText("Read-only", { exact: true }).first()).toBeVisible();
  await expectWordSpacing();
});
