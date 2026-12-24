// Pixel icons, drawn from text. One letter is one pixel of a 16 x 16 icon.

const COLOURS = {
  K: "#000000", W: "#ffffff", g: "#c0c0c0", G: "#808080", D: "#404040",
  r: "#5a0009", R: "#a80c1c", B: "#e02336", P: "#ff8f98", Y: "#f3dfb4", N: "#1a1a5e", T: "#2e8b57",
};

const ICONS = {
  drop: `
.......KK.......
.......KK.......
......KRRK......
......KRRK......
.....KRRRrK.....
.....KRRRrK.....
....KRBRRRrK....
...KRBBRRRRrK...
...KRBRRRRRrK...
..KRBPRRRRRRrK..
..KRBPRRRRRRrK..
..KRBBRRRRRRrK..
..KRRBRRRRRrrK..
...KRRRRRRrrK...
....KKrrrrKK....
......KKKK......`,
  snake: `
................
.KKKKKKKKKKKKKK.
.KWWWgWWWgWWWWK.
.KWWWgWWWgWWWWK.
.KggKKKKKKKgggK.
.KWKRBRBRBRKWWK.
.KWKBKKKKKRKWWK.
.KWKRKWWWKBKWWK.
.KgKKKgggKRKggK.
.KWWWgWWKKBKWWK.
.KWWKKKKKRRKWWK.
.KWKWRBRBRKWWWK.
.KWKKKKKKKgWWWK.
.KBKWgWWWgWWWWK.
.KKKKKKKKKKKKKK.
................`,
  mine: `
.......KK.......
.......KK.......
..KK..KKKK..KK..
..KKKKRRRRKKKK..
...KRRRRRRRrK...
...KRWWRRRRrK...
..KRRWWRRRRRrK..
KKKRRRRRRRRRrKKK
KKKRRRRRRRRRrKKK
..KRRRRRRRRRrK..
...KRRRRRRrrK...
...KrRRRRrrrK...
..KKKKrrrrKKKK..
..KK..KKKK..KK..
.......KK.......
.......KK.......`,
  dungeon: `
KKKKKKKKKKKKKKKK
KRRRKRRRRKRRRRKK
KRRRKRRRRKRRRRKK
KKKKKKKKKKKKKKKK
KRKRRRKKKKRRRKRK
KRKRRKrrrrKRRKRK
KKKKKrrKKrrKKKKK
KRRKKrKKKKrKKRRK
KRRKKrKYYKrKKRRK
KKKKKrKYYKrKKKKK
KRKRKrKYYKrKRKRK
KRKRKrKYYKrKRKRK
KKKKKrKYYKrKKKKK
KRRDDDKYYKDDDRRK
KDDDDDDYYDDDDDDK
KKKKKKKKKKKKKKKK`,
  sheet: `
..KKKKKKKKKKK...
..KWWWWWWWWWKK..
..KWGGWGGWWWKgK.
..KWWWWWWWWWKKKK
..KWGGWGGWWWWWWK
..KWWWWWWWWWWWWK
..KWGGWGGWWWWRRK
..KWWWWWWWWWRRWK
..KWGGWGGWWRRWWK
..KWWWWRRWRRWWWK
..KWGGWWRRRWWWWK
..KWWWWWWRWWWWWK
..KWGGWGGWWWWWWK
..KWWWWWWWWWWWWK
..KKKKKKKKKKKKKK
................`,
  grep: `
..KKKKKKKKKKK...
..KWWWWWWWWWKK..
..KWGGGWGGWWKgK.
..KWWWWWWWWWKKKK
..KWRRRRRRWWWWWK
..KWWWWKKKKWWWWK
..KWGGKPWWgKWGWK
..KWWKPWWWWgKWWK
..KWGKWWWWWgKGWK
..KWWKWWWWWgKWWK
..KWGKgWWWggKGWK
..KWWWKggggKKWWK
..KWGGWKKKKRRKWK
..KWWWWWWWWKRRKK
..KKKKKKKKKKKRRK
.............KK.`,
  skull: `
....KKKKKKKK....
...KYYYYYYYYK...
..KYYYYYYYYYYK..
.KYYYYYYYYYYYYK.
.KYYYYYYYYYYYYK.
.KYKKKYYYYKKKYK.
.KYKRKYYYYKRKYK.
.KYKKKYYYYKKKYK.
.KYYYYYKKYYYYYK.
..KYYYYKKYYYYK..
...KYYYYYYYYK...
...KYKYKKYKYK...
...KYKYKKYKYK...
...KYYYYYYYYK...
....KKKKKKKK....
................`,
  ide: `
KKKKKKKKKKKKKKKK
KrRRRRRRRRRBBggK
KggggggggggggggK
KgKKKKKKKKKKKKgK
KgKWWWWWWWWWWKgK
KgKWRRRWGGGGWKgK
KgKWWWWWWWWWWKgK
KgKWWWRRWGGWWKgK
KgKWWWWWWWWWWKgK
KgKWWWGGGGWWWKgK
KgKWWWWWWWWWWKgK
KgKWRRRWWWWWWKgK
KgKWWWWWWWWWWKgK
KgKKKKKKKKKKKKgK
KggggggggggggggK
KKKKKKKKKKKKKKKK`,
  computer: `
..KKKKKKKKKKKK..
..KggggggggggK..
..KgKKKKKKKKgK..
..KgKrrrrrrKgK..
..KgKrrRRrrKgK..
..KgKrrRRrrKgK..
..KgKrRBRRrKgK..
..KgKrRRRRrKgK..
..KgKrrRRrrKgK..
..KgKKKKKKKKgK..
..KggggggggggK..
..KKKKKKKKKKKK..
.KggggggggggggK.
.KgGGGGGgggKBgK.
.KggggggggggggK.
.KKKKKKKKKKKKKK.`,
  bin: `
.....KKKKKK.....
...KKggggggKK...
..KgGGGGGGGGgK..
..KKKggggggKKK..
..KWgKKKKKKGgK..
...KWgGgGgGGK...
...KWGgGgGgGK...
...KWgGgGgGGK...
...KWGgGgGgGK...
...KWgGgGgGGK...
...KWGgGgGgGK...
...KWgGgGgGGK...
....KgGgGgGK....
....KgggGGGK....
.....KKKKKK.....
................`,
};

/** Paints an icon on a canvas of any whole multiple of 16 pixels. */
export function paintIcon(canvas, name) {
  const rows = ICONS[name].trim().split("\n");
  const size = canvas.width / 16;
  const ink = canvas.getContext("2d");
  rows.forEach((row, y) => {
    [...row].forEach((letter, x) => {
      if (letter === ".") return;
      ink.fillStyle = COLOURS[letter];
      ink.fillRect(x * size, y * size, size, size);
    });
  });
}

/** Replaces the content of every `span[data-icon]` under `root` by its picture. */
export function paintIcons(root) {
  for (const holder of root.querySelectorAll("span[data-icon]")) {
    const canvas = document.createElement("canvas");
    canvas.width = canvas.height = 32;
    canvas.setAttribute("aria-hidden", "true");
    paintIcon(canvas, holder.dataset.icon);
    holder.replaceChildren(canvas);
  }
}
