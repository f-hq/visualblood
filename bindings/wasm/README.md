# visualblood

Zero-import WebAssembly build of the [Visual Blood](https://github.com/f-hq/visualblood) engine for classic Visual Basic (VBA 7.1, VBA 6, VB6, and VBScript). Works in Node.js, browsers, and Web Workers.

Try the live playground at [vb.f-office.org](https://vb.f-office.org).

## Usage (Node.js)

```js
import { readFile } from "node:fs/promises";
import { STATUS, VisualBlood } from "visualblood";

const wasmBytes = await readFile(new URL("./visualblood.wasm", import.meta.resolve("visualblood/visualblood.wasm")));
const vb = await VisualBlood.create(wasmBytes);

const result = vb.run('Sub Main()\nDebug.Print "Hello, Visual Blood"\nEnd Sub\n');
if (result.status === STATUS.OK) {
  console.log(result.output);
}
```

## License

MIT
