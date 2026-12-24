// The letters of the desktop: hard pixels, as Windows drew them in 1998, on every screen.
//
// Both fonts are drawn for this project, in the measures of the old system fonts: capitals are 9
// pixels high and small letters 6. A glyph is the number of its first row, counted from the top of
// the capitals, and then its rows. Row 8 stands on the baseline. `#` is a pixel.

const GLYPHS = `
! 0 # # # # # # # . #
" 0 #.# #.# #.#
# 1 .#.#. .#.#. ##### .#.#. ##### .#.#. .#.#.
$ -1 ..#.. .###. #.#.# #.#.. #.#.. .###. ..#.# ..#.# #.#.# .###. ..#..
% 0 .##...# #..#..# #..#.#. .##..#. ...#... .#..##. .#.#..# #..#..# #...##.
& 0 .##... #..#.. #..#.. .##... .##... #..#.# #...#. #..##. .##..#
' 0 # # #
( 0 ..# .#. .#. #.. #.. #.. #.. #.. .#. .#. ..#
) 0 #.. .#. .#. ..# ..# ..# ..# ..# .#. .#. #..
* 0 #.# .#. #.#
+ 3 ..#.. ..#.. ##### ..#.. ..#..
, 8 .# .# #.
- 5 ###
. 8 #
/ 0 ..# ..# ..# .#. .#. .#. #.. #.. #..
0 0 .###. #...# #...# #...# #...# #...# #...# #...# .###.
1 0 ..#.. ###.. ..#.. ..#.. ..#.. ..#.. ..#.. ..#.. ..#..
2 0 .###. #...# ....# ....# ...#. ..#.. .#... #.... #####
3 0 .###. #...# ....# ....# ..##. ....# ....# #...# .###.
4 0 ...#. ..##. ..##. .#.#. .#.#. #..#. ##### ...#. ...#.
5 0 ##### #.... #.... ####. #...# ....# ....# #...# .###.
6 0 .###. #...# #.... #.... ####. #...# #...# #...# .###.
7 0 ##### ....# ....# ...#. ...#. ..#.. ..#.. .#... .#...
8 0 .###. #...# #...# #...# .###. #...# #...# #...# .###.
9 0 .###. #...# #...# #...# .#### ....# ....# #...# .###.
: 3 # . . . . #
; 3 .# .. .. .. .. .# .# #.
< 2 ...# ..#. .#.. #... .#.. ..#. ...#
= 4 ##### ..... #####
> 2 #... .#.. ..#. ...# ..#. .#.. #...
? 0 .###. #...# ....# ...#. ..#.. ..#.. ..#.. ..... ..#..
@ 0 ..#####.. .#.....#. #..##.#.# #.#..##.# #.#...#.# #.#..##.# #..##.##. .#....... ..#####..
A 0 ...#... ...#... ..#.#.. ..#.#.. .#...#. .#...#. .#####. #.....# #.....#
B 0 #####. #....# #....# #....# #####. #....# #....# #....# #####.
C 0 ..###.. .#...#. #.....# #...... #...... #...... #.....# .#...#. ..###..
D 0 #####.. #....#. #.....# #.....# #.....# #.....# #.....# #....#. #####..
E 0 ###### #..... #..... #..... #####. #..... #..... #..... ######
F 0 ###### #..... #..... #..... #####. #..... #..... #..... #.....
G 0 ..###.. .#...#. #.....# #...... #...### #.....# #.....# .#...## ..###.#
H 0 #.....# #.....# #.....# #.....# ####### #.....# #.....# #.....# #.....#
I 0 # # # # # # # # #
J 0 ....# ....# ....# ....# ....# ....# #...# #...# .###.
K 0 #....# #...#. #..#.. #.#... ##.... #.#... #..#.. #...#. #....#
L 0 #.... #.... #.... #.... #.... #.... #.... #.... #####
M 0 #.....# ##...## ##...## #.#.#.# #.#.#.# #..#..# #..#..# #.....# #.....#
N 0 #.....# ##....# #.#...# #.#...# #..#..# #...#.# #...#.# #....## #.....#
O 0 ..###.. .#...#. #.....# #.....# #.....# #.....# #.....# .#...#. ..###..
P 0 #####. #....# #....# #....# #####. #..... #..... #..... #.....
Q 0 ..###.. .#...#. #.....# #.....# #.....# #.....# #..#..# .#..##. ..###.#
R 0 #####.. #....#. #....#. #....#. #####.. #...#.. #....#. #....#. #.....#
S 0 .####. #....# #..... #..... .####. .....# .....# #....# .####.
T 0 ####### ...#... ...#... ...#... ...#... ...#... ...#... ...#... ...#...
U 0 #.....# #.....# #.....# #.....# #.....# #.....# #.....# .#...#. ..###..
V 0 #.....# #.....# .#...#. .#...#. .#...#. ..#.#.. ..#.#.. ...#... ...#...
W 0 #....#....# #....#....# .#..#.#..#. .#..#.#..#. .#..#.#..#. .#..#.#..#. ..##...##.. ..#.....#.. ..#.....#..
X 0 #.....# .#...#. ..#.#.. ..#.#.. ...#... ..#.#.. ..#.#.. .#...#. #.....#
Y 0 #.....# .#...#. .#...#. ..#.#.. ...#... ...#... ...#... ...#... ...#...
Z 0 ####### .....#. ....#.. ....#.. ...#... ..#.... ..#.... .#..... #######
[ 0 ## #. #. #. #. #. #. #. #. #. ##
\\ 0 #.. #.. #.. .#. .#. .#. ..# ..# ..#
] 0 ## .# .# .# .# .# .# .# .# .# ##
^ 0 ..#.. .#.#. #...#
_ 10 ######
\` 0 #. .#
a 3 .###. ....# .#### #...# #...# .####
b 0 #.... #.... #.... #.##. ##..# #...# #...# ##..# #.##.
c 3 .###. #...# #.... #.... #...# .###.
d 0 ....# ....# ....# .##.# #..## #...# #...# #..## .##.#
e 3 .###. #...# ##### #.... #...# .###.
f 0 .## .#. .#. ### .#. .#. .#. .#. .#.
g 3 .##.# #..## #...# #...# #..## .##.# ....# #...# .###.
h 0 #.... #.... #.... #.##. ##..# #...# #...# #...# #...#
i 1 # . # # # # # #
j 1 .# .. .# .# .# .# .# .# .# .# #.
k 0 #.... #.... #.... #..#. #.#.. ##... #.#.. #..#. #...#
l 0 # # # # # # # # #
m 3 #.##.##. ##..#..# #..#..#. #..#..#. #..#..#. #..#..#.
n 3 #.##. ##..# #...# #...# #...# #...#
o 3 .###. #...# #...# #...# #...# .###.
p 3 #.##. ##..# #...# #...# ##..# #.##. #.... #.... #....
q 3 .##.# #..## #...# #...# #..## .##.# ....# ....# ....#
r 3 #.# ##. #.. #.. #.. #..
s 3 .##. #..# .#.. ..#. #..# .##.
t 1 .#. .#. ### .#. .#. .#. .#. .##
u 3 #...# #...# #...# #...# #..## .##.#
v 3 #...# #...# .#.#. .#.#. ..#.. ..#..
w 3 #...#...# #...#...# .#.#.#.#. .#.#.#.#. ..#...#.. ..#...#..
x 3 #...# .#.#. ..#.. ..#.. .#.#. #...#
y 3 #...# #...# #...# .#.#. .#.#. ..#.. ..#.. .#... #....
z 3 ##### ...#. ..#.. .#... #.... #####
{ 0 ..# .#. .#. .#. .#. #.. .#. .#. .#. .#. ..#
| 0 # # # # # # # # # # #
} 0 #.. .#. .#. .#. .#. ..# .#. .#. .#. .#. #..
~ 4 .##..# #..##.
\u00b7 5 #
\u00b0 0 .#. #.# .#.
\u00b5 3 #...# #...# #...# #...# #..## ###.# #.... #....
\u20ac 0 ..### .#... #.... ####. #.... ####. #.... .#... ..###
\u2013 5 ######
\u2014 5 ##########
\u2026 8 #..#..#
\u0131 3 # # # # # #
`;

/** The letters that differ in the font for code. All of its letters are 5 pixels wide. */
const CODE_GLYPHS = `
% 0 ##..# ##..# ...#. ...#. ..#.. .#... .#... #..## #..##
& 0 .#... #.#.. #.#.. .#... .#... #.#.# #..#. #..#. .##.#
, 7 .##.. .##.. .#... #....
. 7 .##.. .##..
/ 0 ....# ....# ...#. ...#. ..#.. .#... .#... #.... #....
0 0 .###. #...# #..## #..## #.#.# ##..# ##..# #...# .###.
1 0 ..#.. .##.. #.#.. ..#.. ..#.. ..#.. ..#.. ..#.. #####
: 3 .##.. .##.. ..... ..... .##.. .##..
; 3 .##.. .##.. ..... ..... .##.. .##.. .#... #....
@ 0 .###. #...# #..## #.#.# #.#.# #.#.# #..## #.... .###.
A 0 ..#.. ..#.. .#.#. .#.#. .#.#. #...# ##### #...# #...#
B 0 ####. #...# #...# #...# ####. #...# #...# #...# ####.
C 0 .###. #...# #.... #.... #.... #.... #.... #...# .###.
D 0 ####. #...# #...# #...# #...# #...# #...# #...# ####.
E 0 ##### #.... #.... #.... ####. #.... #.... #.... #####
F 0 ##### #.... #.... #.... ####. #.... #.... #.... #....
G 0 .###. #...# #.... #.... #.### #...# #...# #...# .###.
H 0 #...# #...# #...# #...# ##### #...# #...# #...# #...#
I 0 ##### ..#.. ..#.. ..#.. ..#.. ..#.. ..#.. ..#.. #####
J 0 ..### ...#. ...#. ...#. ...#. ...#. ...#. #..#. .##..
K 0 #...# #...# #..#. #.#.. ##... #.#.. #..#. #...# #...#
M 0 #...# ##.## ##.## #.#.# #.#.# #...# #...# #...# #...#
N 0 #...# ##..# ##..# #.#.# #.#.# #..## #..## #...# #...#
O 0 .###. #...# #...# #...# #...# #...# #...# #...# .###.
P 0 ####. #...# #...# #...# ####. #.... #.... #.... #....
Q 0 .###. #...# #...# #...# #...# #...# #.#.# #..#. .##.#
R 0 ####. #...# #...# #...# ####. #.#.. #..#. #...# #...#
S 0 .###. #...# #.... #.... .###. ....# ....# #...# .###.
T 0 ##### ..#.. ..#.. ..#.. ..#.. ..#.. ..#.. ..#.. ..#..
U 0 #...# #...# #...# #...# #...# #...# #...# #...# .###.
V 0 #...# #...# #...# #...# .#.#. .#.#. .#.#. ..#.. ..#..
W 0 #...# #...# #...# #...# #.#.# #.#.# #.#.# .#.#. .#.#.
X 0 #...# #...# .#.#. .#.#. ..#.. .#.#. .#.#. #...# #...#
Y 0 #...# #...# .#.#. .#.#. ..#.. ..#.. ..#.. ..#.. ..#..
Z 0 ##### ....# ...#. ...#. ..#.. .#... .#... #.... #####
\\ 0 #.... #.... .#... .#... ..#.. ...#. ...#. ....# ....#
_ 10 #####
f 0 ..##. .#... .#... ####. .#... .#... .#... .#... .#...
i 1 ..#.. ..... .##.. ..#.. ..#.. ..#.. ..#.. #####
j 1 ...#. ..... ..##. ...#. ...#. ...#. ...#. ...#. ...#. #..#. .##..
l 0 .##.. ..#.. ..#.. ..#.. ..#.. ..#.. ..#.. ..#.. #####
m 3 ##.#. #.#.# #.#.# #.#.# #.#.# #.#.#
r 3 #.##. ##..# #.... #.... #.... #....
s 3 .###. #...# .##.. ...#. #...# .###.
t 1 .#... .#... ####. .#... .#... .#... .#..# ..##.
w 3 #...# #...# #.#.# #.#.# #.#.# .#.#.
~ 4 .#..# #.##.
\u2013 5 #####
\u2014 5 #####
\u2026 8 #.#.#
\u0131 3 .##.. ..#.. ..#.. ..#.. ..#.. #####
`;

/** Marks above and below a letter, by their number in Unicode. The letters with them are composed. */
const MARKS = {
  "\u0300": ["#..", ".#."], "\u0301": ["..#", ".#."], "\u0302": [".#.", "#.#"], "\u0303": [".#.#", "#.#."],
  "\u0308": ["#.#"], "\u030a": [".#.", "#.#", ".#."], "\u030c": ["#.#", ".#."], "\u0327": ["..#", ".#."],
};

/** Rows above the capitals and below the baseline that a line of text may use. */
const ABOVE = 3, CAPITAL = 9, BELOW = 3;
const HEIGHT = ABOVE + CAPITAL + BELOW;

/** Reads a table above. A glyph is a list of its pixels, `[x, y]` from the top of the line. */
function read(table) {
  const font = new Map([[" ", { width: 3, pixels: [] }]]);
  for (const line of table.trim().split("\n")) {
    const [letter, first, ...rows] = line.split(" ");
    const pixels = [];
    rows.forEach((row, y) => [...row].forEach((dot, x) => dot === "#" && pixels.push([x, y + ABOVE + Number(first)])));
    font.set(letter, { width: rows[0].length, pixels });
  }
  return font;
}

const PLAIN = read(GLYPHS);
const CODE = new Map([...PLAIN, ...read(CODE_GLYPHS)]);

/** Puts the marks of a letter such as `é` on its letter. Returns undefined if a part is missing. */
function composed(font, letter) {
  const [base, ...marks] = letter.normalize("NFD");
  const glyph = font.get(base === "i" ? "\u0131" : base);
  if (marks.length === 0 || !glyph || marks.some((mark) => !(mark in MARKS))) return undefined;
  const pixels = [...glyph.pixels];
  const top = Math.min(...pixels.map(([, y]) => y));
  for (const mark of marks) {
    const rows = MARKS[mark];
    const left = Math.max(0, Math.floor((glyph.width - rows[0].length + 1) / 2));
    const from = mark === "\u0327" ? ABOVE + CAPITAL : Math.max(0, top - rows.length - (rows.length > 2 ? 0 : 1));
    rows.forEach((row, y) => [...row].forEach((dot, x) => dot === "#" && pixels.push([left + x, from + y])));
  }
  return { width: glyph.width, pixels };
}

const SANS_STACK = 'Tahoma, "MS Sans Serif", "Liberation Sans", Arial, sans-serif';
const CODE_STACK = '"Lucida Console", Menlo, "DejaVu Sans Mono", "Liberation Mono", monospace';

/** From this size on, a proportional text is one of the outline fonts, without any smoothing. */
const OUTLINE_SIZE = 16;
/** Opacity from which on a smoothed pixel counts as a pixel. */
const HARD = 120;

const scratch = new OffscreenCanvas(1, 1).getContext("2d", { willReadFrequently: true });

/** Draws a text with a font of the system and keeps only whole pixels. The baseline is at `up`. */
function outlined(css, text) {
  scratch.font = css;
  const size = scratch.measureText(text);
  const up = Math.ceil(size.fontBoundingBoxAscent), down = Math.ceil(size.fontBoundingBoxDescent);
  const width = Math.max(1, Math.round(size.width));
  const canvas = scratch.canvas;
  // The room at both sides is for letters that lean out of their width.
  canvas.width = width + 4;
  canvas.height = up + down;
  scratch.font = css;
  scratch.fillText(text, 2, up);
  const { data } = scratch.getImageData(0, 0, canvas.width, canvas.height);
  const pixels = [];
  for (let y = 0; y < canvas.height; y++) {
    for (let x = 0; x < canvas.width; x++) if (data[(y * canvas.width + x) * 4 + 3] >= HARD) pixels.push([x - 2, y]);
  }
  return { width, up, down, pixels };
}

/**
 * How a text looks, as `{ width, up, down, pixels }` in pixels of the page. `width` is how far the
 * pen goes, and `up` how far the baseline is under the first row.
 */
function shape(text, size, isBold, isCode) {
  if (!isCode && size >= OUTLINE_SIZE) return outlined(`${isBold ? "bold " : ""}${size}px ${SANS_STACK}`, text);
  const font = isCode ? CODE : PLAIN;
  const zoom = isCode && size >= 20 ? 2 : 1;
  const step = codeStep(size / zoom);
  const pixels = [];
  let pen = 0;
  for (const letter of text) {
    let glyph = font.get(letter) ?? composed(font, letter);
    if (glyph === undefined) {
      const { width, up, pixels: own } = outlined(`12px ${isCode ? CODE_STACK : SANS_STACK}`, letter);
      glyph = { width: width - 1, pixels: own.map(([x, y]) => [x, y - up + ABOVE + CAPITAL]) };
      font.set(letter, glyph);
    }
    const left = pen + (isCode ? step - 6 + Math.floor((5 - glyph.width) / 2) : 0);
    for (const [x, y] of glyph.pixels) {
      pixels.push([left + x, y]);
      // Windows made a bold letter by printing it twice, one pixel apart.
      if (isBold) pixels.push([left + x + 1, y]);
    }
    pen += isCode ? step : glyph.width + 1 + (isBold && glyph.pixels.length > 0 ? 1 : 0);
  }
  const zoomed = zoom === 1 ? pixels : pixels.flatMap(([x, y]) => [[2 * x, 2 * y], [2 * x + 1, 2 * y], [2 * x, 2 * y + 1], [2 * x + 1, 2 * y + 1]]);
  return { width: pen * zoom, up: (ABOVE + CAPITAL) * zoom, down: BELOW * zoom, pixels: zoomed };
}

/** Width of every letter of the code font. `letter_width` in chrome.blood has the same numbers. */
export function codeStep(size) {
  return size >= 12 ? 7 : 6;
}

/** The smallest numbers of texts that the two caches keep. A cache that is full starts again. */
const KEPT = 3000;

/** Writes texts on a canvas. Pictures of the texts are kept, because most of them stay the same. */
export class Pen {
  #shapes = new Map();
  #pictures = new Map();

  #shape(text, font) {
    const key = `${font.size}|${font.isBold}|${font.isCode}|${text}`;
    let found = this.#shapes.get(key);
    if (found === undefined) {
      if (this.#shapes.size >= KEPT) this.#shapes.clear();
      found = shape(text, font.size, font.isBold, font.isCode);
      this.#shapes.set(key, found);
    }
    return found;
  }

  measure(text, font) {
    return this.#shape(text, font).width;
  }

  /** The text in one colour, as a small canvas with one pixel for each point. */
  #picture(text, font, [red, green, blue, alpha]) {
    const key = `${font.size}|${font.isBold}|${font.isCode}|${red},${green},${blue},${alpha}|${text}`;
    let found = this.#pictures.get(key);
    if (found === undefined) {
      if (this.#pictures.size >= KEPT) this.#pictures.clear();
      const { up, down, pixels, width } = this.#shape(text, font);
      const canvas = new OffscreenCanvas(width + 6, up + down);
      const image = new ImageData(canvas.width, canvas.height);
      for (const [x, y] of pixels) {
        const at = (y * canvas.width + x + 2) * 4;
        if (y < 0 || y >= canvas.height || x < -2 || x >= width + 4) continue;
        image.data[at] = red;
        image.data[at + 1] = green;
        image.data[at + 2] = blue;
        image.data[at + 3] = alpha;
      }
      canvas.getContext("2d").putImageData(image, 0, 0);
      found = { canvas, up };
      this.#pictures.set(key, found);
    }
    return found;
  }

  /**
   * Writes one line with its baseline at `y`. Both numbers are points, and `scale` pixels of the
   * screen are one point. The canvas must have no transformation of its own.
   */
  write(ctx, text, font, colour, x, y, scale) {
    if (text === "" || colour[3] === 0) return;
    const { canvas, up } = this.#picture(text, font, colour);
    const left = Math.round((Math.round(x) - 2) * scale), top = Math.round((Math.round(y) - up) * scale);
    ctx.imageSmoothingEnabled = false;
    ctx.drawImage(canvas, 0, 0, canvas.width, canvas.height, left, top, Math.round(canvas.width * scale), Math.round(canvas.height * scale));
  }
}
