.PHONY: check check-all check-blood-ui check-c-abi check-excel check-native check-parity check-python check-rc1 check-reproducible check-tasks check-vb98-native check-wasm check-word public-check public-stage
check:
	@sh tools/check-plan.sh
	@sh tools/test-public-sync.sh
	@sh tools/check-blood.sh

# Everything. check-blood-ui also needs Google Chrome.
check-all: check check-tasks check-native check-python check-c-abi check-wasm check-parity check-word check-excel check-reproducible check-blood-ui check-vb98-native

# The first release candidate, as committed: licenses, limits of access, documented commands, check-all.
check-rc1:
	@sh tools/check-rc1.sh

# Whole tasks from outside, each with a watchdog for time and memory.
check-tasks:
	@sh tools/check-tasks.sh

# The programs that `vb build` makes, against Excel, cscript.exe and `vb run`.
check-native:
	@sh tools/check-native.sh

check-python:
	@for dir in reference diff bench native coverage; do python3 -m unittest discover -s tools/$$dir -p 'test_*.py' || exit 1; done

check-c-abi:
	@sh tools/check-c-abi.sh

# The vb program, the C library, the Rust crate and the WebAssembly module against each other and Excel.
check-parity:
	@sh tools/check-parity.sh

check-reproducible:
	@sh tools/check-reproducible.sh

# The mock Word document against what Microsoft Word did.
check-word:
	@sh tools/check-word.sh

check-excel:
	@sh tools/check-excel.sh

check-wasm:
	@sh tools/check-wasm.sh

check-blood-ui:
	@sh tools/check-blood-ui.sh

# The same desktop as a program of its own. It opens no window here.
check-vb98-native:
	@sh tools/build-vb98-native.sh --check
	@sh tools/build-vb98-native.sh

public-check:
	@ruby tools/public-sync.rb check

public-stage:
	@ruby tools/public-sync.rb stage
