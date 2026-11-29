# Test, seed and live targets for microsoft-sharepoint-v2 (SharePoint and OneDrive, 5.0.0).
#   make test                                  offline pytest with a coverage gate (no tenant, no box)
#   make seed INSTANCE=<alias> SHAREPOINT_SCRATCH_PREFIX=<prefix> SHAREPOINT_PROTECTED_PREFIXES=<prefixes>
#                                              writes a tagged scratch root into scratch/seed.json
#   make live INSTANCE=<alias>                 live run on one box (instance is required)
#   make chained INSTANCE=<alias>              positive paths of restore_version, revoke_permission, diff snapshot
# Credentials for the app registration and the lab site load from an envrun file (never printed):
#   make seed INSTANCE=<alias> LIVE_ENV=~/path/to/.env.m365
#   make live INSTANCE=<alias> LIVE_ENV=~/path/to/.env.m365
# Setup: see README "Setting up a test environment".

VENV ?= .venv
PY ?= python3
PYTHON := $(VENV)/bin/python
PYFSR ?= pyfsr
COV_MIN ?= 80
INSTANCE ?=
LIVE_ENV ?=
SHAREPOINT_SCRATCH_PREFIX ?=
SHAREPOINT_PROTECTED_PREFIXES ?=

ENVRUN := $(if $(LIVE_ENV),envrun $(LIVE_ENV) --,)

.PHONY: setup test seed live chained

setup: $(VENV)/.installed

$(VENV)/.installed: requirements-dev.txt
	$(PY) -m venv $(VENV)
	$(VENV)/bin/pip install -q -r requirements-dev.txt pytest-cov $(PYFSR)
	@touch $@

test: setup
	$(PYTHON) -m pytest -q tests --cov=. --cov-config=.coveragerc --cov-report=term --cov-fail-under=$(COV_MIN)

seed: setup
	@test -n "$(INSTANCE)" || { echo "usage: make seed INSTANCE=<pyfsr-alias>" >&2; exit 2; }
	$(ENVRUN) env PYFSR_INSTANCE=$(INSTANCE) SHAREPOINT_SCRATCH_PREFIX="$(SHAREPOINT_SCRATCH_PREFIX)" \
		SHAREPOINT_PROTECTED_PREFIXES="$(SHAREPOINT_PROTECTED_PREFIXES)" \
		$(PYTHON) tools/seed_sharepoint.py --instance $(INSTANCE)

live: setup
	@test -n "$(INSTANCE)" || { echo "usage: make live INSTANCE=<pyfsr-alias>" >&2; exit 2; }
	$(ENVRUN) env $(PYTHON) -m pyfsr.connector_live --instance $(INSTANCE)

chained: setup
	@test -n "$(INSTANCE)" || { echo "usage: make chained INSTANCE=<pyfsr-alias>" >&2; exit 2; }
	$(ENVRUN) env PYFSR_INSTANCE=$(INSTANCE) $(PYTHON) tools/live_chained.py --instance $(INSTANCE)
