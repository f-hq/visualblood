.PHONY: check public-check public-stage
check:
	@sh tools/check-plan.sh
	@sh tools/test-public-sync.sh
	@sh tools/check-blood.sh

public-check:
	@ruby tools/public-sync.rb check

public-stage:
	@ruby tools/public-sync.rb stage
