PYTHON ?= python3
.PHONY: help build verify compile clean

help:
	@echo "make build                         Compile all templates"
	@echo "make verify                        Compile, validate and render previews"
	@echo "make compile FILE=templates/...tex  Compile one template"
	@echo "make clean                         Remove only compiler scratch files"

build:
	$(PYTHON) scripts/build_all.py

verify:
	$(PYTHON) scripts/build_all.py --verify --previews --strict-layout

compile:
	$(PYTHON) scripts/build_all.py "$(FILE)" --verify --previews --strict-layout

clean:
	$(PYTHON) -c "from pathlib import Path; import shutil; p=Path('.build'); shutil.rmtree(p) if p.is_dir() else None"
