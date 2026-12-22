# Build a single, fully self-contained HTML file from src/.
#
#   make         -> dist/bga_viewer.html
#   make test    -> build, then run the browser tests (needs Node and Playwright, see README)
#   make exe     -> build, then the desktop app desktop/target/release/bga_viewer (needs Rust)
#   make clean
#
# src/index.html links its parts normally (so it can also be opened while editing).
# Every whole-line tag of these forms is replaced by the file's contents:
#   <link rel="stylesheet" href="FILE">                     -> <style>…</style>
#   <script src="FILE"></script>                            -> <script>…</script>
#   <script id="…" type="text/plain" data-src="FILE"></script> -> data block (demo CSV, licenses)

SRC_DIR := src
OUT     := dist/bga_viewer.html
SOURCES := $(SRC_DIR)/index.html $(SRC_DIR)/style.css $(SRC_DIR)/app.js $(SRC_DIR)/xlsx_patch.js $(SRC_DIR)/csv_patch.js $(SRC_DIR)/desktop.js \
           $(wildcard $(SRC_DIR)/demo_*.csv) \
           $(SRC_DIR)/vendor/xlsx.full.min.js $(SRC_DIR)/vendor/xlsx.LICENSE

define INLINE_AWK
function emit(f,   line) {
	f = dir "/" f
	while ((getline line < f) > 0) print line
	close(f)
}
function attr(s, name) {
	sub(".*" name "=\"", "", s); sub("\".*", "", s); return s
}
/^[ \t]*<link rel="stylesheet" href="[^"]+">[ \t]*$$/ {
	print "<style>"; emit(attr($$0, "href")); print "</style>"; next
}
/^[ \t]*<script src="[^"]+"><\/script>[ \t]*$$/ {
	print "<script>"; emit(attr($$0, "src")); print "</script>"; next
}
/^[ \t]*<script [^>]*data-src="[^"]+"><\/script>[ \t]*$$/ {
	open = $$0; sub(/ data-src="[^"]+"><\/script>.*/, ">", open); sub(/^[ \t]*/, "", open)
	print open; emit(attr($$0, "data-src")); print "</script>"; next
}
{ print }
endef
export INLINE_AWK

.PHONY: all test exe clean
all: $(OUT)

$(OUT): $(SOURCES) Makefile
	@mkdir -p $(dir $@)
	@# an inlined file must not close the <script>/<style> it is placed in
	@if grep -il '</script' $(filter-out %/index.html %.css,$(SOURCES)) || \
	    grep -il '</style' $(filter %.css,$(SOURCES)); then \
		echo "error: file above would close the tag it is inlined into" >&2; exit 1; fi
	awk -v dir=$(SRC_DIR) "$$INLINE_AWK" $(SRC_DIR)/index.html > $@.tmp
	@if grep -n -e '<script src=' -e 'rel="stylesheet"' -e 'data-src=.*></script>' $@.tmp; then \
		echo "error: tag above was not inlined" >&2; rm -f $@.tmp; exit 1; fi
	@mv $@.tmp $@
	@echo "built $@ ($$(du -k $@ | cut -f1) KiB)"

test: $(OUT)
	node --test tests/*.test.js

exe: $(OUT)
	cd desktop && cargo test --locked && cargo build --locked --release

clean:
	rm -rf dist
