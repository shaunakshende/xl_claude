# make              build build/localXL.dmg
# make install      build the app and copy it to Applications
# make install-cli  also make "xl" work in every terminal (after make install)
# make run          build the app and open it
# make test         run the quick tests
# make test-excel   test against the real Excel, in a throwaway workbook (Excel must be open)
# make clean        delete everything that was built

# The app is put together outside the project: iCloud tags apps on a synced Desktop, which breaks signing.
STAGE    := $(HOME)/Library/Caches/localXL-build
APP      := $(STAGE)/localXL.app
DMG      := build/localXL.dmg
TARGET   := $(shell uname -m)-apple-macos13.0
SHARED   := Sources/Shared/Core.swift
CLI      := $(SHARED) $(wildcard Sources/xl/*.swift)
GUI      := $(SHARED) $(wildcard Sources/App/*.swift)
SWIFTC   := swiftc -swift-version 5 -target $(TARGET)
APPDIR   ?= /Applications
BINDIR   ?= $(HOME)/.local/bin

# The terminal. This exact version is downloaded and checked once, then kept in STAGE.
TERM_VERSION := 1.21.0
TERM_SHA256  := c419a6dec7f5ad24510c647ae8386a49a2c5a4f8cb17005a240b4d46217f8028
TERM_DIR     := $(STAGE)/SwiftTerm-$(TERM_VERSION)
TERM_LIB     := $(TERM_DIR)/libSwiftTerm.a

.PHONY: all app install install-cli run test test-excel clean

all: $(DMG)
app: $(APP)

$(TERM_LIB):
	rm -rf "$(TERM_DIR)"
	mkdir -p "$(TERM_DIR)/source"
	curl -fsSL "https://github.com/migueldeicaza/SwiftTerm/archive/refs/tags/v$(TERM_VERSION).tar.gz" -o "$(TERM_DIR)/source.tar.gz"
	echo "$(TERM_SHA256)  $(TERM_DIR)/source.tar.gz" | shasum -a 256 -c -
	tar xzf "$(TERM_DIR)/source.tar.gz" -C "$(TERM_DIR)/source" --strip-components 1
	@# SwiftTerm's own build writes this file.
	echo 'enum SwiftTermBuildInfo { static let tag: String? = "v$(TERM_VERSION)", branch: String? = nil, version = "$(TERM_VERSION)" }' \
	  > "$(TERM_DIR)/source/Sources/SwiftTerm/BuildInfo.swift"
	cd "$(TERM_DIR)" && find source/Sources/SwiftTerm -name '*.swift' -not -path '*/iOS/*' > files.txt && \
	  $(SWIFTC) -O -wmo -parse-as-library -suppress-warnings -module-name SwiftTerm -emit-module -emit-module-path SwiftTerm.swiftmodule \
	    -emit-library -static -o libSwiftTerm.a @files.txt

build/xl: $(CLI) Resources/guide.md
	mkdir -p build
	$(SWIFTC) -O -o $@ $(CLI)
	cp Resources/guide.md build/

$(APP): $(TERM_LIB) $(GUI) build/xl LICENSE Resources/Info.plist build/AppIcon.icns Makefile
	rm -rf $@
	mkdir -p $@/Contents/MacOS $@/Contents/Resources/Licenses $@/Contents/Helpers
	$(SWIFTC) -O -o $@/Contents/MacOS/localXL $(GUI) -I "$(TERM_DIR)" -L "$(TERM_DIR)" -lSwiftTerm
	cp build/xl $@/Contents/Helpers/
	cp Resources/Info.plist $@/Contents/
	cp build/AppIcon.icns Resources/guide.md $@/Contents/Resources/
	cp LICENSE $@/Contents/Resources/Licenses/
	cp "$(TERM_DIR)/source/LICENSE" $@/Contents/Resources/Licenses/SwiftTerm.txt
	codesign --force --sign - $@/Contents/Helpers/xl
	codesign --force --sign - $@
	codesign --verify --strict $@

$(DMG): $(APP)
	rm -rf "$(STAGE)/dmg" $@
	mkdir -p build "$(STAGE)/dmg"
	cp -R "$(APP)" "$(STAGE)/dmg/"
	ln -s /Applications "$(STAGE)/dmg/Applications"
	hdiutil create -quiet -volname localXL -srcfolder "$(STAGE)/dmg" -format UDZO $@
	rm -rf "$(STAGE)/dmg"
	@echo "Built $@"

build/AppIcon.icns: Resources/icon.swift Resources/logo.svg
	mkdir -p build/AppIcon.iconset
	swift Resources/icon.swift Resources/logo.svg build/icon.png
	for s in 16 32 128 256 512; do \
	  sips -z $$s $$s build/icon.png --out build/AppIcon.iconset/icon_$${s}x$${s}.png >/dev/null; \
	  sips -z $$((s*2)) $$((s*2)) build/icon.png --out build/AppIcon.iconset/icon_$${s}x$${s}@2x.png >/dev/null; \
	done
	iconutil -c icns -o $@ build/AppIcon.iconset

build/tests: $(SHARED) Tests/main.swift
	mkdir -p build
	$(SWIFTC) -o $@ $^

test: build/tests
	build/tests

test-excel: build/xl
	bash Tests/excel.sh build/xl && bash Tests/errors.sh build/xl

run: $(APP)
	open $(APP)

# Checks first, because building replaces the copy that "make run" opens.
install:
	@! pgrep -xq localXL || { echo "Quit localXL first, then try again." >&2; exit 1; }
	$(MAKE) app
	rm -rf "$(APPDIR)/localXL.app"
	ditto "$(APP)" "$(APPDIR)/localXL.app"
	@echo "Installed $(APPDIR)/localXL.app"

install-cli:
	@test -x "$(APPDIR)/localXL.app/Contents/Helpers/xl" || { echo "Run make install first." >&2; exit 1; }
	@test ! -e "$(BINDIR)/xl" -o -L "$(BINDIR)/xl" || { echo "$(BINDIR)/xl already exists and isn't a link, so it was left alone." >&2; exit 1; }
	mkdir -p "$(BINDIR)"
	ln -sfn "$(APPDIR)/localXL.app/Contents/Helpers/xl" "$(BINDIR)/xl"

clean:
	rm -rf build "$(STAGE)"
