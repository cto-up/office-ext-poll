SHELL := /bin/bash
.DEFAULT_GOAL := help
.PHONY: help install dev test check test-all build pack submit

# The address of your Office. Once for all: git config office.address https://acme.office.example
OFFICE ?= $(shell git config office.address)
ifneq ($(strip $(OFFICE)),)
export OFFICE_URL := $(if $(findstring ://,$(OFFICE)),,https://)$(strip $(OFFICE))
endif

help: ## What you can run
	@awk -F':.*## ' '/^[a-z-]+:.*## / { printf "  make %-14s %s\n", $$1, $$2 }' $(MAKEFILE_LIST)

install: ## The packages
	npm install

dev: ## Poll in your test organization, again at each save. Ctrl+C removes it
	npm run dev

test: ## Types, unit tests and build
	npm test

check: ## What Office's catalog would refuse
	npm run check

test-all: test check ## Everything, before a push

build: ## The page as Office takes it
	npm run build

pack: ## extension.zip, to add it to one organization by hand
	npm run pack

submit: ## This version to the catalog: OFFICE=https://acme.office.example. It asks for the provider's key
	@[ -n "$$OFFICE_URL" ] || { echo "Say which Office: make submit OFFICE=https://acme.office.example"; exit 1; }
	@if [ -z "$$OFFICE_PROVIDER_KEY" ]; then \
	  read -rsp "Provider's key (nothing is displayed): " OFFICE_PROVIDER_KEY; echo; export OFFICE_PROVIDER_KEY; \
	fi; \
	npm run submit
