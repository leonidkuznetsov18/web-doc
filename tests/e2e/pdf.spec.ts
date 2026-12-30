import { expect, test, type Page } from "@playwright/test";

const fontCorpus = [
  "pdfjs-mmtype1.pdf",
  "pdfjs-arabic-cid-truetype.pdf",
  "pdfjs-cff-cid.pdf",
  "pdfjs-standard-fonts.pdf",
  "pdfjs-noembed-jis7.pdf",
  "pdfjs-complex-truetype.pdf",
] as const;

test("PDF.js renders the font matrix without rectangle fallback or external network", async ({
  page,
}) => {
  const requests: string[] = [];
  const consoleMessages: string[] = [];
  page.on("request", (request) => requests.push(request.url()));
  page.on("console", (message) => consoleMessages.push(message.text()));
  await page.goto("/");
  const results = await page.evaluate(async (fileNames) => {
    const { ViewerClient } = (await import("/main.js")) as any;
    const client = ViewerClient.create({
      assetBaseUrl: new URL("/", location.href),
    });
    const output: Array<{
      fileName: string;
      width: number;
      height: number;
      darkPixels: number;
      solidRectangles: number;
      textLength: number;
    }> = [];
    for (const fileName of fileNames) {
      const viewer = client.createViewer();
      const bytes = new Uint8Array(
        await (await fetch(`/corpus/${fileName}`)).arrayBuffer(),
      );
      await viewer.load(bytes, { fileName });
      const canvas = document.createElement("canvas");
      await viewer.renderPage(0, canvas, {
        zoom: 1,
        devicePixelRatio: 1,
      });
      const pixels = canvas
        .getContext("2d")!
        .getImageData(0, 0, canvas.width, canvas.height);
      let darkPixels = 0;
      for (let offset = 0; offset < pixels.data.length; offset += 4)
        if (
          pixels.data[offset]! < 225 ||
          pixels.data[offset + 1]! < 225 ||
          pixels.data[offset + 2]! < 225
        )
          darkPixels += 1;
      output.push({
        fileName,
        width: canvas.width,
        height: canvas.height,
        darkPixels,
        solidRectangles: countSolidBlackRectangles(pixels),
        textLength: (await viewer.getPageText(0)).length,
      });
      await viewer.destroy();
    }
    await client.destroy();
    return output;

    function countSolidBlackRectangles(image: ImageData): number {
      const { width, height, data } = image;
      const visited = new Uint8Array(width * height);
      let rectangles = 0;
      for (let start = 0; start < visited.length; start += 1) {
        if (visited[start] || !isBlack(start)) continue;
        const stack = [start];
        visited[start] = 1;
        let pixels = 0;
        let left = width;
        let right = 0;
        let top = height;
        let bottom = 0;
        while (stack.length > 0) {
          const current = stack.pop()!;
          const x = current % width;
          const y = Math.floor(current / width);
          pixels += 1;
          left = Math.min(left, x);
          right = Math.max(right, x);
          top = Math.min(top, y);
          bottom = Math.max(bottom, y);
          for (const next of [
            x > 0 ? current - 1 : -1,
            x + 1 < width ? current + 1 : -1,
            y > 0 ? current - width : -1,
            y + 1 < height ? current + width : -1,
          ]) {
            if (next >= 0 && !visited[next] && isBlack(next)) {
              visited[next] = 1;
              stack.push(next);
            }
          }
        }
        const boxWidth = right - left + 1;
        const boxHeight = bottom - top + 1;
        if (
          boxWidth >= 6 &&
          boxHeight >= 8 &&
          boxWidth * boxHeight >= 80 &&
          pixels / (boxWidth * boxHeight) >= 0.9
        )
          rectangles += 1;
      }
      return rectangles;

      function isBlack(pixel: number): boolean {
        const offset = pixel * 4;
        return (
          data[offset]! < 24 &&
          data[offset + 1]! < 24 &&
          data[offset + 2]! < 24 &&
          data[offset + 3]! > 240
        );
      }
    }
  }, fontCorpus);

  expect(results).toHaveLength(fontCorpus.length);
  for (const result of results) {
    expect(result.width, result.fileName).toBeGreaterThan(20);
    expect(result.height, result.fileName).toBeGreaterThan(20);
    expect(result.darkPixels, result.fileName).toBeGreaterThan(20);
    expect(result.solidRectangles, result.fileName).toBeLessThan(3);
  }
  expect(
    results.find((result) => result.fileName.includes("arabic"))?.textLength,
  ).toBeGreaterThan(0);

  const urls = requests.map((request) => new URL(request));
  expect(new Set(urls.map((url) => url.host))).toEqual(
    new Set(["127.0.0.1:4173"]),
  );
  expect(
    urls.some((url) => url.pathname === "/workers/pdf.worker.min.mjs"),
  ).toBe(true);
  expect(
    urls.some((url) =>
      url.pathname.startsWith("/assets/pdfjs/standard_fonts/"),
    ),
  ).toBe(true);
  expect(
    urls.some((url) => url.pathname.startsWith("/assets/pdfjs/cmaps/")),
  ).toBe(true);
  expect(
    consoleMessages.filter((message) =>
      message.includes("Math.sumPrecise is not a function"),
    ),
  ).toEqual([]);
});

test("PDF.js render cancellation stays typed during destroy", async ({
  page,
}) => {
  await page.goto("/");
  const code = await page.evaluate(async () => {
    const { ViewerClient } = (await import("/main.js")) as any;
    const client = ViewerClient.create({
      assetBaseUrl: new URL("/", location.href),
    });
    const viewer = client.createViewer();
    const bytes = new Uint8Array(
      await (await fetch("/corpus/pdfjs-standard-fonts.pdf")).arrayBuffer(),
    );
    await viewer.load(bytes, { fileName: "pdfjs-standard-fonts.pdf" });
    const rendering = viewer
      .renderPage(0, document.createElement("canvas"), {
        zoom: 4,
        devicePixelRatio: 2,
      })
      .then(
        () => "completed",
        (error: { code?: string }) => error.code ?? "unknown",
      );
    await viewer.destroy();
    const result = await rendering;
    await client.destroy();
    return result;
  });

  expect(["aborted", "completed"]).toContain(code);
});

test("PDF.js renders documents with link annotations", async ({ page }) => {
  const messages: string[] = [];
  page.on("console", (message) => messages.push(message.text()));
  await page.goto("/");
  const bytes = [...createLinkAnnotationPdf()];
  const result = await page.evaluate(async (input) => {
    const { ViewerClient } = (await import("/main.js")) as any;
    const client = ViewerClient.create({
      assetBaseUrl: new URL("/", location.href),
    });
    const viewer = client.createViewer();
    await viewer.load(new Uint8Array(input), { fileName: "link.pdf" });
    const canvas = document.createElement("canvas");
    await viewer.renderPage(0, canvas, { zoom: 1, devicePixelRatio: 1 });
    const image = canvas
      .getContext("2d")!
      .getImageData(0, 0, canvas.width, canvas.height).data;
    let darkPixels = 0;
    for (let offset = 0; offset < image.length; offset += 4)
      if (image[offset]! < 220) darkPixels += 1;
    const text = await viewer.getPageText(0);
    await viewer.destroy();
    await client.destroy();
    return { darkPixels, text };
  }, bytes);

  expect(result.darkPixels).toBeGreaterThan(10);
  expect(result.text).toContain("Linked page");
  expect(messages.filter((message) => message.includes("sumPrecise"))).toEqual(
    [],
  );
});

test.describe("PDF links", () => {
  const allowed = "https://example.com/guide";
  const page1 = {
    content:
      "BT /F1 14 Tf 40 250 Td (Read the guide before you start) Tj 0 -40 Td (Refused address) Tj 0 -40 Td (Script) Tj 0 -40 Td (Data) Tj 0 -40 Td (Go to the third page) Tj ET",
    links: [
      // Covers the word "guide" only, not the rest of its line.
      uriLink([100, 246, 136, 264], allowed),
      uriLink([40, 206, 145, 224], "https://refused.example/"),
      uriLink([40, 166, 80, 184], "javascript:document.title='ran'"),
      uriLink([40, 126, 80, 144], "data:text/html,ran"),
      `<< /Type /Annot /Subtype /Link /Rect [40 86 170 104] /Dest [${pageObject(2)} 0 R /XYZ 0 300 0] >>`,
      // A link without text under it, like one on a picture.
      uriLink([250, 40, 380, 120], allowed),
    ],
  };
  const pages = [
    page1,
    ...["Second", "Third", "Fourth"].map((text) => ({
      content: `BT /F1 14 Tf 40 250 Td (${text} page) Tj ET`,
      links: [],
    })),
  ];

  test("stay inert until the host passes allowLink", async ({ page }) => {
    await openPdf(page, createPdf(pages));
    await expect(page.locator("[data-page-index] a")).toHaveCount(0);
    await clickPage(page, 118, 45);
    await clickPage(page, 100, 205);
    expect(await followed(page)).toEqual([]);
    expect(await currentPage(page)).toBe(0);
  });

  test("open the addresses the host allows and no others", async ({
    context,
    page,
  }) => {
    await context.route("https://example.com/**", (route) =>
      route.fulfill({ contentType: "text/html", body: "<p>Guide</p>" }),
    );
    await openPdf(page, createPdf(pages), [allowed]);
    await expect(page.locator("[data-page-index] a")).toHaveCount(3);
    // The host is never asked about a script or an inline document.
    expect(
      await page.evaluate(() => (window as any).__links.asked as string[]),
    ).toEqual([allowed, "https://refused.example/", allowed]);

    // The refused, script and data links, and the words beside the allowed one.
    for (const [x, y] of [
      [90, 85],
      [60, 125],
      [60, 165],
      [70, 45],
      [200, 45],
    ] as const)
      await clickPage(page, x, y);
    expect(await followed(page)).toEqual([]);

    const slot = page.locator('div[data-page-index="0"]');
    await movePage(page, 118, 45);
    await expect(slot).toHaveCSS("cursor", "pointer");
    await expect(slot).toHaveAttribute("title", allowed);
    const [opened] = await Promise.all([
      context.waitForEvent("page"),
      clickPage(page, 118, 45),
    ]);
    await opened.waitForLoadState();
    expect(opened.url()).toBe(allowed);
    expect(
      await opened.evaluate(() => [window.opener, document.referrer]),
    ).toEqual([null, ""]);
    await opened.close();
    await movePage(page, 200, 45);
    await expect(slot).toHaveCSS("cursor", "text");
    await expect(slot).toHaveAttribute("title", "");
  });

  test("go to their page inside the document", async ({ page }) => {
    await openPdf(page, createPdf(pages), []);
    await expect(page.locator("[data-page-index] a")).toHaveCount(1);
    await clickPage(page, 100, 205);
    expect(await currentPage(page)).toBe(2);
    await expect(
      page.locator('[data-page-index="2"] [data-start]'),
    ).toBeInViewport();
    expect(page.context().pages()).toHaveLength(1);

    // From the keyboard, which keeps scrolling the document afterwards.
    await page.evaluate(() => (window as any).__links.viewer.goToPage(0));
    await page.getByRole("link", { name: "Page 3" }).press("Enter");
    expect(await currentPage(page)).toBe(2);
    await expect(page.locator('div[data-page-index="0"]')).toHaveCount(0);
    const scrollTop = () =>
      page
        .locator('[data-zrimo="viewport"]')
        .evaluate((element) => element.scrollTop);
    const before = await scrollTop();
    await page.keyboard.press("ArrowDown");
    expect(await scrollTop()).toBeGreaterThan(before);
  });

  test("leave text selection and panning to a drag", async ({ page }) => {
    await openPdf(page, createPdf(pages), [allowed]);
    await expect(page.locator("[data-page-index] a")).toHaveCount(3);
    await dragPage(page, [104, 45], [200, 45]);
    const selected = await page.evaluate(() => getSelection()?.toString());
    expect(selected).toMatch(/uide before/);
    expect(await followed(page)).toEqual([]);

    // Nothing to select under the second link, so the drag pans.
    await dragPage(page, [315, 240], [315, 180]);
    await expect
      .poll(() =>
        page
          .locator('[data-zrimo="viewport"]')
          .evaluate((element) => element.scrollTop),
      )
      .toBe(60);
    expect(await followed(page)).toEqual([]);
  });

  test("follow zoom and page recycling", async ({ page }) => {
    await openPdf(page, createPdf(pages), []);
    const link = page.locator('[data-page-index="0"] a');
    await expect(link).toHaveCount(1);
    // Read in the frame that applies the zoom, before the page is repainted.
    for (const zoom of [2, 0.5, 1]) {
      const box = await link.evaluate(async (anchor, zoom) => {
        (window as any).__links.viewer.setZoom(zoom);
        await new Promise(requestAnimationFrame);
        const { left, top, width, height } = anchor.getBoundingClientRect();
        const origin = anchor
          .closest("div[data-page-index]")!
          .getBoundingClientRect();
        return [left - origin.left, top - origin.top, width, height].map(
          (value) => Math.round(value / zoom),
        );
      }, zoom);
      expect(box).toEqual([40, 196, 130, 18]);
    }
    await page.evaluate(() => (window as any).__links.viewer.goToPage(3));
    await expect(link).toHaveCount(0);
    await page.evaluate(() => (window as any).__links.viewer.goToPage(0));
    await expect(link).toHaveCount(1);
    await clickPage(page, 100, 205);
    expect(await currentPage(page)).toBe(2);
  });

  test("reach no further than their page, the last on top", async ({
    page,
  }) => {
    const whole = uriLink([-500, -500, 900, 800], "https://example.com/whole");
    await openPdf(
      page,
      createPdf([
        pages[1]!,
        {
          content: pages[2]!.content,
          links: [whole, uriLink([40, 246, 120, 264], allowed)],
        },
      ]),
      [allowed, "https://example.com/whole"],
    );
    await expect(page.locator("[data-page-index] a")).toHaveCount(2);
    // On the first page, then in the gap between the pages.
    await clickPage(page, 60, 45);
    await clickPage(page, 60, 312);
    expect(await followed(page)).toEqual([]);
    await page.evaluate(() => (window as any).__links.viewer.goToPage(1));
    await clickPage(page, 60, 45, 1);
    await clickPage(page, 200, 200, 1);
    expect(await followed(page)).toEqual([
      allowed,
      "https://example.com/whole",
    ]);
  });

  test("keep their page when an edit moves it", async ({ page }) => {
    await openPdf(page, createPdf(pages), []);
    await expect(page.getByRole("link", { name: "Page 3" })).toHaveCount(1);
    await page.evaluate(async () => {
      const session = await (window as any).__links.viewer.edit();
      await session.deletePage({ pageIndex: 1 });
    });
    await expect(page.getByRole("link", { name: "Page 2" })).toHaveCount(1);
    await clickPage(page, 100, 205);
    expect(await currentPage(page)).toBe(1);
  });
});

/** Shows a PDF; `allow` lists what `allowLink` accepts, or leaves the option out. */
async function openPdf(
  page: Page,
  bytes: Uint8Array,
  allow?: readonly string[],
): Promise<void> {
  await page.goto("/");
  await page.evaluate(
    async ({ input, allow }) => {
      const { ViewerClient } = (await import("/main.js")) as any;
      const container = document.createElement("div");
      Object.assign(container.style, { width: "600px", height: "400px" });
      document.body.replaceChildren(container);
      const asked: string[] = [];
      const followed: string[] = [];
      document.addEventListener(
        "click",
        ({ target }) => {
          if (target instanceof HTMLAnchorElement) followed.push(target.href);
        },
        true,
      );
      const viewer = ViewerClient.create({
        assetBaseUrl: new URL("/", location.href),
      }).createViewer({
        container,
        ...(allow && {
          allowLink: (url: string) => {
            asked.push(url);
            return allow.includes(url);
          },
        }),
      });
      Object.assign(window, { __links: { viewer, asked, followed } });
      await viewer.load(new Uint8Array(input), { fileName: "links.pdf" });
    },
    { input: [...bytes], allow },
  );
  await expect(
    page.locator('[data-page-index="0"] [data-start]').first(),
  ).toBeAttached();
}

/** The links clicked so far, by the viewer or the reader. */
function followed(page: Page): Promise<string[]> {
  return page.evaluate(() => (window as any).__links.followed);
}

function currentPage(page: Page): Promise<number> {
  return page.evaluate(() => (window as any).__links.viewer.state.pageIndex);
}

async function movePage(
  page: Page,
  x: number,
  y: number,
  pageIndex = 0,
): Promise<void> {
  const point = await page.evaluate(
    ({ x, y, pageIndex }) =>
      (window as any).__links.viewer.pageToClient(pageIndex, {
        x,
        y,
        width: 0,
        height: 0,
      }) as { left: number; top: number },
    { x, y, pageIndex },
  );
  await page.mouse.move(point.left, point.top);
}

async function clickPage(
  page: Page,
  x: number,
  y: number,
  pageIndex = 0,
): Promise<void> {
  await movePage(page, x, y, pageIndex);
  await page.mouse.down();
  await page.mouse.up();
}

async function dragPage(
  page: Page,
  from: readonly [number, number],
  to: readonly [number, number],
): Promise<void> {
  await movePage(page, ...from);
  await page.mouse.down();
  await movePage(page, ...to);
  await page.mouse.up();
}

function uriLink(rect: readonly number[], uri: string): string {
  return `<< /Type /Annot /Subtype /Link /Rect [${rect.join(" ")}] /A << /S /URI /URI (${uri}) >> >>`;
}

/** The object number `createPdf` gives a page, for a link that goes there. */
function pageObject(pageIndex: number): number {
  return 4 + pageIndex * 2;
}

function createPdf(
  pages: readonly {
    readonly content: string;
    readonly links: readonly string[];
  }[],
): Uint8Array {
  return assemblePdf([
    "<< /Type /Catalog /Pages 2 0 R >>",
    `<< /Type /Pages /Kids [${pages.map((_, index) => `${pageObject(index)} 0 R`).join(" ")}] /Count ${pages.length} >>`,
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    ...pages.flatMap(({ content, links }, index) => [
      `<< /Type /Page /Parent 2 0 R /MediaBox [0 0 400 300] /Resources << /Font << /F1 3 0 R >> >> /Contents ${pageObject(index) + 1} 0 R /Annots [${links.join(" ")}] >>`,
      `<< /Length ${content.length} >>\nstream\n${content}\nendstream`,
    ]),
  ]);
}

function createLinkAnnotationPdf(): Uint8Array {
  const content = "BT /F1 14 Tf 20 100 Td (Linked page) Tj ET";
  return assemblePdf([
    "<< /Type /Catalog /Pages 2 0 R >>",
    "<< /Type /Pages /Kids [3 0 R] /Count 1 >>",
    "<< /Type /Page /Parent 2 0 R /MediaBox [0 0 200 200] /Resources << /Font << /F1 5 0 R >> >> /Contents 4 0 R /Annots [6 0 R] >>",
    `<< /Length ${content.length} >>\nstream\n${content}\nendstream`,
    "<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>",
    "<< /Type /Annot /Subtype /Link /Rect [15 90 120 120] /Border [0 0 0] /A << /S /URI /URI (https://example.com/) >> >>",
  ]);
}

function assemblePdf(objects: readonly string[]): Uint8Array {
  const encoder = new TextEncoder();
  let body = "%PDF-1.7\n%synthetic\n";
  const offsets = [0];
  for (let index = 0; index < objects.length; index += 1) {
    offsets.push(encoder.encode(body).byteLength);
    body += `${index + 1} 0 obj\n${objects[index]}\nendobj\n`;
  }
  const xref = encoder.encode(body).byteLength;
  body += `xref\n0 ${objects.length + 1}\n`;
  body += "0000000000 65535 f \n";
  for (const offset of offsets.slice(1))
    body += `${String(offset).padStart(10, "0")} 00000 n \n`;
  body += `trailer\n<< /Size ${objects.length + 1} /Root 1 0 R >>\nstartxref\n${xref}\n%%EOF\n`;
  return encoder.encode(body);
}
