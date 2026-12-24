.PHONY: check check-all check-blood-ui check-c-abi check-python check-wasm public-check public-stage
check:
	@sh tools/check-plan.sh
	@sh tools/test-public-sync.sh
	@sh tools/check-blood.sh

# Everything. check-blood-ui also needs Google Chrome.
check-all: check check-python check-c-abi check-wasm check-blood-ui

check-python:
	@for dir in reference diff bench; do python3 -m unittest discover -s tools/$$dir -p 'test_*.py' || exit 1; done

check-c-abi:
	@sh tools/check-c-abi.sh

check-wasm:
	@sh tools/check-wasm.sh

check-blood-ui:
	@sh tools/check-blood-ui.sh

public-check:
	@ruby tools/public-sync.rb check

public-stage:
	@ruby tools/public-sync.rb stage
