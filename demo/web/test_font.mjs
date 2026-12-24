// Checks the pixel fonts in Node: node --test demo/web/test_font.mjs
import assert from "node:assert/strict";
import { test } from "node:test";

/** Enough of a canvas for font.mjs: it keeps the pictures that are put on it. */
globalThis.ImageData = class {
  constructor(width, height) { Object.assign(this, { width, height, data: new Uint8ClampedArray(width * height * 4) }); }
};
let outlines = 0;
globalThis.OffscreenCanvas = class {
  constructor(width, height) { Object.assign(this, { width, height }); }
  getContext() {
    const canvas = this;
    return {
      canvas,
      putImageData(image) { canvas.image = image; },
      measureText: () => ({ width: 5, fontBoundingBoxAscent: 9, fontBoundingBoxDescent: 3 }),
      fillText() { outlines++; },
      getImageData: () => new ImageData(canvas.width, canvas.height),
    };
  }
};
const { Pen, codeStep } = await import("./font.mjs");

const SANS = { size: 12, isBold: false, isCode: false };
const BOLD = { ...SANS, isBold: true };
const CODE = { size: 13, isBold: false, isCode: true };

/** Writes a text and returns its picture as rows of `#` and `.`, and every opacity in it. */
function picture(text, font, scale = 1) {
  let drawn;
  const ctx = { drawImage: (canvas, ...place) => (drawn = { canvas, place }) };
  new Pen().write(ctx, text, font, [1, 2, 3, 255], 10, 20, scale);
  assert.equal(ctx.imageSmoothingEnabled, false);
  const { image } = drawn.canvas;
  const rows = [], opacities = new Set();
  for (let y = 0; y < image.height; y++) {
    let row = "";
    for (let x = 0; x < image.width; x++) {
      const alpha = image.data[(y * image.width + x) * 4 + 3];
      opacities.add(alpha);
      row += alpha > 0 ? "#" : ".";
    }
    rows.push(row);
  }
  return { rows, opacities, place: drawn.place };
}

const ascii = Array.from({ length: 95 }, (_, i) => String.fromCharCode(32 + i));

test("both fonts have every letter of ASCII, and all of them differ", () => {
  for (const font of [SANS, CODE]) {
    const seen = new Map();
    for (const letter of ascii) {
      const { rows, opacities } = picture(letter, font);
      assert.ok(rows.join("").includes("#") === (letter !== " "), letter);
      assert.deepEqual([...opacities].filter((a) => a !== 0 && a !== 255), [], "only whole pixels");
      const same = seen.get(rows.join("/"));
      // I and l were one line each in the old font too.
      if (font !== SANS || letter !== "l") assert.equal(same, undefined, `${letter} looks like ${same}`);
      seen.set(rows.join("/"), letter);
    }
  }
  assert.equal(outlines, 0, "no letter came from a font of the system");
});

test("letters stand on the baseline and stay in their line", () => {
  for (const font of [SANS, BOLD, CODE]) {
    for (const letter of "ABCDEFGHIKLMNOPRSTUVWXYZabcdehiklmnorstuvwxz0123456789") {
      const { rows } = picture(letter, font);
      assert.ok(rows[11].includes("#") && !rows[12].includes("#"), `${letter} stands on row 11`);
    }
    for (const letter of "gjpqy") assert.ok(picture(letter, font).rows[14].includes("#"), letter);
  }
});

test("a bold letter is the letter printed twice", () => {
  const pen = new Pen();
  assert.equal(pen.measure("Start", BOLD), pen.measure("Start", SANS) + 5);
  const plain = picture("H", SANS).rows, bold = picture("H", BOLD).rows;
  plain.forEach((row, y) => [...row].forEach((dot, x) => dot === "#" && assert.ok(bold[y][x] === "#" && bold[y][x + 1] === "#")));
});

test("every letter of the code font is equally wide", () => {
  const pen = new Pen();
  for (const letter of [...ascii, "é", "Ä", "\u4e00"]) assert.equal(pen.measure(letter, CODE), 7, letter);
  assert.deepEqual([codeStep(11), codeStep(13)], [6, 7]);
  assert.equal(pen.measure("ab", { ...CODE, size: 24 }), 28);
});

test("letters with marks are composed, and unknown ones come from the system without grey", () => {
  outlines = 0;
  for (const letter of "éèêëáàâäãåíìîïóòôöõúùûüñçÉÄÖÜÇÑÅ") {
    const plain = picture(letter.normalize("NFD")[0], SANS).rows.join("");
    assert.notEqual(picture(letter, SANS).rows.join(""), plain, letter);
  }
  assert.equal(outlines, 0);
  picture("\u4e00", SANS);
  assert.equal(outlines, 1);
});

test("a pixel of the font is a square of whole pixels on a sharp screen", () => {
  assert.deepEqual(picture("H", SANS, 1).place.slice(4), [8, 8, 14, 15]);
  assert.deepEqual(picture("H", SANS, 2).place.slice(4), [16, 16, 28, 30]);
  assert.deepEqual(picture("H", SANS, 3).place.slice(4), [24, 24, 42, 45]);
});
