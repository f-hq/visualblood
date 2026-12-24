<p align="center">
  <img src="assets/visual-blood-logo.svg" alt="Visual Blood" width="596">
</p>

# Visual Blood

Visual Blood is a planned interpreter for classic Visual Basic, written in [Blood](https://blood-lang.org/).
Its first goal is to run VBA 7.1 source files on the command line and let applications supply their own objects.

The interpreter is still in design. There is no executable to install.
The [implementation plan](docs/PLAN.md) describes how the same engine could later run VB6 and VBScript programs.

## A first program

The first version of the proposed `vb` command will run [this module](tests/examples/hello.bas).

```vb
Option Explicit

Public Sub Main()
    Debug.Print "Hello, Visual Blood"
End Sub
```

```console
$ vb run tests/examples/hello.bas
Hello, Visual Blood
```

## Compatibility with Office

The [VBA test module](tests/probes/VbaProbes.bas) exercises behavior that affects real macros.
For example, a second pair of parentheses around an argument can change whether a procedure updates the caller's variable.
The [test guide](docs/TESTING.md) explains how to collect results in Word or Excel.
The supplied predictions still need a run in Microsoft Office.

## License

[MIT](LICENSE)
