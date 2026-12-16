const { test, expect } = require("@playwright/test");
const path = require("node:path");

test.beforeEach(async ({ page }) => {
  await page.route("https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js", route =>
    route.fulfill({ path: require.resolve("xlsx") })
  );
  await page.goto("/");
});

async function enterCell(page, address, value) {
  await page.locator("#nameBox").fill(address);
  await page.locator("#nameBox").press("Enter");
  await page.locator("#formulaInput").fill(value);
  await page.locator("#formulaInput").press("Enter");
}

function cell(page, row, column) {
  return page.locator(`#gridCanvas .cell[data-r="${row}"][data-c="${column}"]`);
}

test("typing a value updates the selected cell", async ({ page }) => {
  await cell(page, 0, 0).dblclick();
  const editor = cell(page, 0, 0).locator("input");
  await editor.fill("typed value");
  await editor.press("Enter");
  await expect(cell(page, 0, 0)).toHaveText("typed value");
});

test("formulas recalculate from referenced cells", async ({ page }) => {
  await enterCell(page, "A1", "2");
  await enterCell(page, "A2", "3");
  await enterCell(page, "A3", "=SUM(A1:A2)");
  await expect(cell(page, 2, 0)).toHaveText("5");
});

test("delete removes contents without affecting neighboring cells", async ({ page }) => {
  await enterCell(page, "A1", "keep");
  await enterCell(page, "B1", "remove");
  await page.locator("#nameBox").fill("B1");
  await page.locator("#nameBox").press("Enter");
  await page.getByRole("button", { name: "Home" }).click();
  await page.locator('#ribbon button[title="Clear"]').click();
  await expect(cell(page, 0, 0)).toHaveText("keep");
  await expect(cell(page, 0, 1)).toBeEmpty();
});

test("undo and redo restore typed values", async ({ page }) => {
  await enterCell(page, "A1", "history");
  await page.keyboard.press("Control+Z");
  await expect(cell(page, 0, 0)).toBeEmpty();
  await page.keyboard.press("Control+Y");
  await expect(cell(page, 0, 0)).toHaveText("history");
});

test("sorting keeps row values together", async ({ page }) => {
  await enterCell(page, "A1", "3");
  await enterCell(page, "B1", "third");
  await enterCell(page, "A2", "1");
  await enterCell(page, "B2", "first");
  await enterCell(page, "A3", "2");
  await enterCell(page, "B3", "second");
  await cell(page, 0, 0).click();
  await cell(page, 2, 1).click({ modifiers: ["Shift"] });
  await page.locator('#ribbon button[title="Sort A-Z"]').click();
  await expect(cell(page, 0, 0)).toHaveText("1");
  await expect(cell(page, 0, 1)).toHaveText("first");
  await expect(cell(page, 1, 0)).toHaveText("2");
  await expect(cell(page, 1, 1)).toHaveText("second");
  await expect(cell(page, 2, 0)).toHaveText("3");
  await expect(cell(page, 2, 1)).toHaveText("third");
});

test("inserting and deleting a row shifts data reversibly", async ({ page }) => {
  await enterCell(page, "A1", "above");
  await enterCell(page, "A2", "move me");
  await enterCell(page, "B2", "keep with row");
  await page.locator("#rowHeaders .row-header").nth(1).click();
  await page.getByRole("button", { name: "Insert" }).click();
  await page.locator('#ribbon button[title="Insert Rows"]').click();
  await expect(cell(page, 0, 0)).toHaveText("above");
  await expect(cell(page, 1, 0)).toBeEmpty();
  await expect(cell(page, 2, 0)).toHaveText("move me");
  await expect(cell(page, 2, 1)).toHaveText("keep with row");
  await page.locator("#rowHeaders .row-header").nth(1).click();
  await page.locator('#ribbon button[title="Delete Rows"]').click();
  await expect(cell(page, 0, 0)).toHaveText("above");
  await expect(cell(page, 1, 0)).toHaveText("move me");
  await expect(cell(page, 1, 1)).toHaveText("keep with row");
});

test("edits autosave and survive a refresh with the previous version backed up", async ({ page }) => {
  await enterCell(page, "A1", "old");
  await enterCell(page, "A1", "new");
  const saved = await page.evaluate(() => JSON.parse(localStorage.getItem("excel-workbook")));
  const backup = await page.evaluate(() => JSON.parse(localStorage.getItem("excel-workbook-backup")));
  expect(saved[0].cells["0:0"].raw).toBe("new");
  expect(backup[0].cells["0:0"].raw).toBe("old");
  await page.reload();
  await expect(cell(page, 0, 0)).toHaveText("new");
});

test("saved XLSX reopens with values and formulas intact", async ({ page }, testInfo) => {
  await enterCell(page, "A1", "4");
  await enterCell(page, "A2", "6");
  await enterCell(page, "A3", "=SUM(A1:A2)");
  await enterCell(page, "A4", "merged");
  await cell(page, 3, 0).click();
  await cell(page, 3, 1).click({ modifiers: ["Shift"] });
  await page.locator('#ribbon button[title="Merge"]').click();
  await page.getByRole("button", { name: "Merge & Center" }).click();
  await page.getByRole("button", { name: "File" }).click();
  const downloadPromise = page.waitForEvent("download");
  await page.locator('#ribbon button[title="Save"]').click();
  const download = await downloadPromise;
  const file = path.join(testInfo.outputDir, download.suggestedFilename());
  await download.saveAs(file);
  await page.locator("#fileInput").setInputFiles(file);
  await expect(cell(page, 0, 0)).toHaveText("4");
  await expect(cell(page, 1, 0)).toHaveText("6");
  await expect(cell(page, 2, 0)).toHaveText("10");
  await expect(cell(page, 3, 0)).toHaveText("merged");
  await expect(cell(page, 3, 1)).toHaveCount(0);
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem("excel-workbook"))[0].merges)).toEqual([{ r1: 3, c1: 0, r2: 3, c2: 1 }]);
});

test("save failures are clearly reported", async ({ page }) => {
  await page.evaluate(() => {
    const original = Storage.prototype.setItem;
    Storage.prototype.setItem = function (key, value) {
      if (key === "excel-workbook") throw new Error("storage full");
      return original.call(this, key, value);
    };
  });
  await enterCell(page, "A1", "unsaved");
  await expect(page.locator("#toast")).toContainText("Could not save workbook");
});

test("a selected cell block highlights all intersecting headings", async ({ page }) => {
  await cell(page, 0, 0).click();
  await cell(page, 1, 3).click({ modifiers: ["Shift"] });
  await expect(page.locator("#columnHeaders .header-cell.active-header")).toHaveText(["A", "B", "C", "D"]);
  await expect(page.locator("#rowHeaders .row-header.active-header")).toHaveText(["1", "2"]);
});

test("cell borders alone draw the grid and the Gridlines command toggles them", async ({ page }) => {
  const canvas = page.locator("#gridCanvas");
  const firstCell = cell(page, 0, 0);
  await expect.poll(() => canvas.evaluate(el => getComputedStyle(el).backgroundImage)).toBe("none");
  await expect.poll(() => firstCell.evaluate(el => getComputedStyle(el).borderRightWidth)).toBe("1px");
  await page.getByRole("button", { name: "View" }).click();
  await page.locator('#ribbon button[title="Gridlines"]').click();
  await expect(page.locator("body")).toHaveClass(/no-gridlines/);
  await expect.poll(() => firstCell.evaluate(el => getComputedStyle(el).borderRightColor)).toBe("rgba(0, 0, 0, 0)");
  await page.locator('#ribbon button[title="Gridlines"]').click();
  await expect(page.locator("body")).not.toHaveClass(/no-gridlines/);
  await expect.poll(() => firstCell.evaluate(el => getComputedStyle(el).borderRightColor)).not.toBe("rgba(0, 0, 0, 0)");
});

test("headers and cells remain aligned after resizing, AutoFit, and zoom", async ({ page }) => {
  const columnHandle = page.locator("#columnHeaders .column-resize-handle").first();
  let box = await columnHandle.boundingBox();
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
  await page.mouse.down();
  await page.mouse.move(box.x + box.width / 2 + 35, box.y + box.height / 2);
  await page.mouse.up();

  const rowHandle = page.locator("#rowHeaders .row-resize-handle").first();
  box = await rowHandle.boundingBox();
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2);
  await page.mouse.down();
  await page.mouse.move(box.x + box.width / 2, box.y + box.height / 2 + 14);
  await page.mouse.up();

  const expectAligned = async () => {
    const column = await page.evaluate(() => {
      const header = document.querySelector("#columnHeaders .header-cell");
      const cell = document.querySelector('#gridCanvas .cell[data-r="0"][data-c="0"]');
      return [header.getBoundingClientRect().left, header.getBoundingClientRect().width, cell.getBoundingClientRect().left, cell.getBoundingClientRect().width];
    });
    const row = await page.evaluate(() => {
      const header = document.querySelector("#rowHeaders .row-header");
      const cell = document.querySelector('#gridCanvas .cell[data-r="0"][data-c="0"]');
      return [header.getBoundingClientRect().top, header.getBoundingClientRect().height, cell.getBoundingClientRect().top, cell.getBoundingClientRect().height];
    });
    expect(column[0]).toBeCloseTo(column[2], 1);
    expect(column[1]).toBeCloseTo(column[3], 1);
    expect(row[0]).toBeCloseTo(row[2], 1);
    expect(row[1]).toBeCloseTo(row[3], 1);
  };

  await expectAligned();
  await page.locator("#zoom").evaluate(el => {
    el.value = "120";
    el.dispatchEvent(new Event("input", { bubbles: true }));
  });
  await expectAligned();
  await page.getByRole("button", { name: "Page Layout" }).click();
  await page.locator('#ribbon button[title="AutoFit"]').click();
  await expectAligned();
});

test("inserting at a full sheet boundary reports the conflict without moving data", async ({ page }) => {
  await page.evaluate(() => {
    select(1999, 0);
    setCell(1999, 0, "boundary data");
    select(1999, 0);
    commandInsert("row");
  });
  await expect(page.locator("#toast")).toContainText("Cannot insert rows");
  expect(await page.evaluate(() => valueAt(1999, 0))).toBe("boundary data");
});

test("Merge & Center warns before discarding data and supports undo, redo, and refresh", async ({ page }) => {
  await enterCell(page, "A1", "kept");
  await enterCell(page, "B1", "discarded");
  await cell(page, 0, 0).click();
  await cell(page, 0, 1).click({ modifiers: ["Shift"] });

  page.once("dialog", dialog => dialog.dismiss());
  await page.locator('#ribbon button[title="Merge"]').click();
  await page.getByRole("button", { name: "Merge & Center" }).click();
  await expect(cell(page, 0, 0)).toHaveText("kept");
  await expect(cell(page, 0, 1)).toHaveText("discarded");
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem("excel-workbook"))[0].merges)).toEqual([]);

  page.once("dialog", dialog => dialog.accept());
  await page.locator('#ribbon button[title="Merge"]').click();
  await page.getByRole("button", { name: "Merge & Center" }).click();
  await expect(cell(page, 0, 0)).toHaveText("kept");
  await expect(cell(page, 0, 1)).toHaveCount(0);
  expect(await page.locator("#nameBox").inputValue()).toBe("A1:B1");

  await page.keyboard.press("Control+Z");
  await expect(cell(page, 0, 1)).toHaveText("discarded");
  await page.keyboard.press("Control+Y");
  await expect(cell(page, 0, 1)).toHaveCount(0);
  await page.reload();
  await expect(cell(page, 0, 1)).toHaveCount(0);
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem("excel-workbook"))[0].merges)).toEqual([{ r1: 0, c1: 0, r2: 0, c2: 1 }]);
});

test("Merge Across merges each row and Unmerge restores the cell grid", async ({ page }) => {
  await enterCell(page, "A1", "row one");
  await enterCell(page, "B1", "discard one");
  await enterCell(page, "A2", "row two");
  await enterCell(page, "B2", "discard two");
  await cell(page, 0, 0).click();
  await cell(page, 1, 1).click({ modifiers: ["Shift"] });

  page.once("dialog", dialog => dialog.accept());
  await page.locator('#ribbon button[title="Merge"]').click();
  await page.getByRole("button", { name: "Merge Across" }).click();
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem("excel-workbook"))[0].merges)).toEqual([
    { r1: 0, c1: 0, r2: 0, c2: 1 },
    { r1: 1, c1: 0, r2: 1, c2: 1 }
  ]);
  await expect(cell(page, 0, 1)).toHaveCount(0);
  await expect(cell(page, 1, 1)).toHaveCount(0);

  await page.locator('#ribbon button[title="Merge"]').click();
  await page.getByRole("button", { name: "Unmerge" }).click();
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem("excel-workbook"))[0].merges)).toEqual([]);
  await expect(cell(page, 0, 1)).toBeAttached();
  await expect(cell(page, 1, 1)).toBeAttached();
});

test("copy, sort, and row insertion preserve merged ranges", async ({ page }) => {
  await page.evaluate(() => {
    setCell(0, 0, "title");
    selectRange({ row: 0, col: 0 }, { row: 0, col: 1 });
    commandMerge("center");
  });
  await page.locator('#ribbon button[title="Copy"]').click();
  await page.locator("#nameBox").fill("D1");
  await page.locator("#nameBox").press("Enter");
  await page.locator('#ribbon button[title="Paste"]').click();
  await expect(cell(page, 0, 3)).toHaveText("title");
  await expect(cell(page, 0, 4)).toHaveCount(0);

  await page.evaluate(() => {
    selectRange({ row: 0, col: 0 }, { row: 1, col: 4 });
    commandSort();
  });
  await expect(page.locator("#toast")).toContainText("Cannot sort");
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem("excel-workbook"))[0].merges)).toHaveLength(2);

  await page.evaluate(() => {
    select(0, 0);
    commandInsert("row");
  });
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem("excel-workbook"))[0].merges)).toEqual([
    { r1: 1, c1: 0, r2: 1, c2: 1 },
    { r1: 1, c1: 3, r2: 1, c2: 4 }
  ]);
  await expect(cell(page, 1, 0)).toHaveText("title");
  await expect(cell(page, 1, 4)).toHaveCount(0);
});

test("AI merge action merges the requested range", async ({ page }) => {
  await enterCell(page, "A1", "AI value");
  await page.evaluate(() => aiAction({ name: "mergeCells", args: { range: "A1:B1", mode: "center" } }));
  await expect(cell(page, 0, 0)).toHaveText("AI value");
  await expect(cell(page, 0, 1)).toHaveCount(0);
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem("excel-workbook"))[0].merges)).toEqual([{ r1: 0, c1: 0, r2: 0, c2: 1 }]);
});

test("design preview preserves values and formulas, applies as one undoable change", async ({ page }) => {
  await enterCell(page, "A1", "Quarterly Results");
  await enterCell(page, "A2", "Item");
  await enterCell(page, "B2", "Amount");
  await enterCell(page, "A3", "Revenue");
  await enterCell(page, "B3", "=SUM(10,20)");
  await enterCell(page, "A4", "Total");
  await enterCell(page, "B4", "=SUM(B3:B3)");

  const before = await page.evaluate(() => JSON.stringify(JSON.parse(localStorage.getItem("excel-workbook"))));
  const result = await page.evaluate(() => aiAction({ name: "designPreview", args: { range: "A1:D4", style: "professional" } }));
  expect(result).toBe("preview");
  await expect(page.locator("#designPreviewDialog")).toBeVisible();
  expect(await page.evaluate(() => JSON.stringify(JSON.parse(localStorage.getItem("excel-workbook"))))).toBe(before);

  await page.locator("#designPreviewStyle").selectOption("colourful");
  await page.locator("#designPreviewApply").click();
  await expect(cell(page, 0, 0)).toHaveText("Quarterly Results");
  await expect(cell(page, 2, 1)).toHaveText("$30.00");
  await expect(cell(page, 3, 1)).toHaveText("$30.00");
  expect(await page.evaluate(() => {
    const sheet = JSON.parse(localStorage.getItem("excel-workbook"))[0];
    return {
      title: sheet.cells["0:0"].raw,
      formula: sheet.cells["2:1"].raw,
      totalFormula: sheet.cells["3:1"].raw,
      titleMerge: sheet.merges,
      frozenRows: sheet.freezeRows,
      bold: sheet.cells["1:0"].bold,
      numberFormat: sheet.cells["2:1"].format
    };
  })).toEqual({
    title: "Quarterly Results",
    formula: "=SUM(10,20)",
    totalFormula: "=SUM(B3:B3)",
    titleMerge: [{ r1: 0, c1: 0, r2: 0, c2: 3 }],
    frozenRows: 2,
    bold: true,
    numberFormat: "currency"
  });

  await page.keyboard.press("Control+Z");
  expect(await page.evaluate(() => {
    const sheet = JSON.parse(localStorage.getItem("excel-workbook"))[0];
    return [sheet.cells["2:1"].raw, sheet.cells["3:1"].raw, sheet.merges, sheet.freezeRows, sheet.cells["1:0"].bold];
  })).toEqual(["=SUM(10,20)", "=SUM(B3:B3)", [], 0, undefined]);
});

test("AI range formatting changes only styles and can be undone", async ({ page }) => {
  await enterCell(page, "A1", "text");
  await enterCell(page, "B1", "=2+3");
  const result = await page.evaluate(() => aiAction({
    name: "formatRange",
    args: { range: "A1:B1", styles: { fill: "#dce8f1", color: "#20303c", fontSize: 14, bold: true, align: "center", border: "#9bb1c1" } }
  }));
  expect(result).toBe(true);
  await expect(cell(page, 0, 0)).toHaveCSS("font-weight", "700");
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem("excel-workbook"))[0].cells["0:1"].raw)).toBe("=2+3");
  await page.keyboard.press("Control+Z");
  await expect(cell(page, 0, 0)).not.toHaveCSS("font-weight", "700");
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem("excel-workbook"))[0].cells["0:1"].raw)).toBe("=2+3");
});

test("freeze rows stay visible after scrolling and persist through refresh", async ({ page }) => {
  await enterCell(page, "A1", "frozen heading");
  await page.evaluate(() => aiAction({ name: "freezeRows", args: { count: 1 } }));
  await page.locator("#viewport").evaluate(el => { el.scrollTop = 500; el.dispatchEvent(new Event("scroll")) });
  await expect.poll(() => cell(page, 0, 0).evaluate(el => el.getBoundingClientRect().top)).toBeCloseTo(
    await page.locator("#viewport").evaluate(el => el.getBoundingClientRect().top), 0
  );
  await page.reload();
  expect(await page.evaluate(() => JSON.parse(localStorage.getItem("excel-workbook"))[0].freezeRows)).toBe(1);
});

test("ribbon controls fit without horizontal scrolling on every tab and viewport", async ({ page }) => {
  for (const width of [1280, 1024, 390]) {
    await page.setViewportSize({ width, height: 768 });
    for (const tab of ["File", "Home", "Insert", "Page Layout", "Formulas", "Data", "View"]) {
      await page.getByRole("button", { name: tab, exact: true }).click();
      const ribbon = await page.locator("#ribbon").evaluate(element => ({
        clientWidth: element.clientWidth,
        scrollWidth: element.scrollWidth,
        height: element.clientHeight,
        buttonOutside: Array.from(element.querySelectorAll("button")).some(button => button.getBoundingClientRect().right > element.getBoundingClientRect().right + 1),
        buttonOverlap: Array.from(element.querySelectorAll("button")).some((button, index, buttons) => {
          const box = button.getBoundingClientRect();
          return buttons.slice(index + 1).some(other => {
            const next = other.getBoundingClientRect();
            return box.left < next.right && box.right > next.left && box.top < next.bottom && box.bottom > next.top;
          });
        }),
        labelsVisible: Array.from(element.querySelectorAll("button span")).every(label => getComputedStyle(label).display !== "none")
      }));
      expect(ribbon.scrollWidth, `${tab} at ${width}px`).toBeLessThanOrEqual(ribbon.clientWidth + 1);
      expect(ribbon.buttonOutside, `${tab} button outside at ${width}px`).toBe(false);
      expect(ribbon.buttonOverlap, `${tab} buttons overlap at ${width}px`).toBe(false);
      if (width >= 781) expect(ribbon.labelsVisible, `${tab} labels should be visible at ${width}px`).toBe(true);
      if (width >= 781) expect(ribbon.height, `${tab} at ${width}px should stay on one row`).toBeLessThanOrEqual(52);
    }
  }
});

test("alignment ribbon buttons are labeled and set cell text alignment", async ({ page }) => {
  await page.setViewportSize({ width: 1024, height: 768 });
  const alignmentButtons = page.locator("#ribbon .group-align button");
  await expect(alignmentButtons).toHaveCount(3);
  await expect(alignmentButtons.locator("span")).toHaveText(["Left", "Center", "Right"]);

  await enterCell(page, "A1", "alignment test");
  await cell(page, 0, 0).click();
  for (const alignment of ["Center", "Right", "Left"]) {
    await page.locator(`#ribbon button[title="${alignment}"]`).click();
    await expect(cell(page, 0, 0)).toHaveCSS("text-align", alignment.toLowerCase());
  }
});

test("theme toggle enables dark mode and AI helper can be collapsed and reopened", async ({ page }) => {
  await expect(page.locator("#aiPanel")).toBeVisible();
  await expect(page.locator("body")).toHaveClass(/dark/);
  await page.locator("#themeBtn").click();
  await expect(page.locator("body")).not.toHaveClass(/dark/);
  await page.locator("#themeBtn").click();
  await expect(page.locator("body")).toHaveClass(/dark/);
  await expect(page.locator("body")).toHaveCSS("color-scheme", "dark");
  expect(await page.locator("#viewport").evaluate(el => getComputedStyle(el, "::-webkit-scrollbar-thumb").backgroundColor)).toBe("rgb(58, 58, 58)");
  await expect(page.locator(".statusbar label")).toHaveCSS("background-color", "rgb(25, 25, 25)");
  await expect(page.locator("#aiPanel")).toBeVisible();
  await page.locator("#aiClose").click();
  await expect(page.locator("#aiPanel")).toBeHidden();
  await page.locator("#aiBtn").click();
  await expect(page.locator("#aiPanel")).toBeVisible();
  await expect(page.locator("#workspace")).not.toHaveClass(/ai-collapsed/);
});

test("AI input, attachment, and send button share a row; Enter submits the prompt", async ({ page }) => {
  await page.route("https://wordflow.tarakshchoudhary.workers.dev/v1/chat/completions", route =>
    route.fulfill({
      status: 200,
      contentType: "application/json",
      body: JSON.stringify({ choices: [{ message: { content: JSON.stringify({ message: "Received through Enter.", action: null }) } }] })
    })
  );
  const controls = await page.evaluate(() => ["aiAttach", "aiInput"].map(id => {
    const box = document.getElementById(id).getBoundingClientRect();
    return { top: box.top, bottom: box.bottom };
  }).concat([document.querySelector('#aiForm button[type="submit"]')].map(button => {
    const box = button.getBoundingClientRect();
    return { top: box.top, bottom: box.bottom };
  })));
  expect(Math.max(...controls.map(box => box.top)) - Math.min(...controls.map(box => box.top))).toBeLessThan(3);

  await page.locator("#aiInput").fill("Say hello without changing the workbook.");
  await page.locator("#aiInput").press("Enter");
  await expect(page.locator("#aiMessages .ai-message.user").last()).toContainText("Say hello without changing the workbook.");
  await expect(page.locator("#aiMessages .ai-message.assistant").last()).toContainText("Received through Enter.");
  await expect(page.locator("#aiInput")).toHaveValue("");
});
