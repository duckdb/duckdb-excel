.PHONY: clean clean_all test_local_debug test_local_release

PROJ_DIR := $(dir $(abspath $(lastword $(MAKEFILE_LIST))))

EXTENSION_NAME=excel

# Mark the extension as C_STRUCT_UNSTABLE: DuckDB 2.x requires the _init_c_api_v2 entrypoint.
# Binaries load only in the exact TARGET_DUCKDB_VERSION, which a DuckDB development build reports as its source id.
USE_UNSTABLE_C_API=1
CAPI_VERSION=2

# duckdb-neo's neo-to-2.1 branch needs DuckDB main. The bindings are generated from the headers of the DuckDB checkout
# in DUCKDB_SOURCE_DIR, which must be at this commit, and the tests run against its build in DUCKDB_BUILD_DIR.
TARGET_DUCKDB_VERSION=17c33f61e2
# A checkout inside the project, as the CI tools make, takes precedence over one next to it
ifneq ($(wildcard $(PROJ_DIR)duckdb/src/include/duckdb_v2.h),)
	DUCKDB_SOURCE_DIR?=$(PROJ_DIR)duckdb
else
	DUCKDB_SOURCE_DIR?=$(abspath $(PROJ_DIR)../duckdb)
endif
DUCKDB_BUILD_DIR?=$(DUCKDB_SOURCE_DIR)/build/reldebug
export DUCKDB_INCLUDE_DIR=$(DUCKDB_SOURCE_DIR)/src/include
export DUCKDB_LIB_DIR=$(DUCKDB_BUILD_DIR)/src

# No Python wheel is at TARGET_DUCKDB_VERSION, so the wheel only serves the configure helpers, and the SQL tests use
# DuckDB's own test runner instead of the Python one.
DUCKDB_TEST_VERSION=main

all: configure debug

# Include makefiles from DuckDB
include extension-ci-tools/makefiles/c_api_extensions/base.Makefile
include extension-ci-tools/makefiles/c_api_extensions/rust.Makefile

# Build workspace libraries rather than the CI tools' Wasm example target.
IS_EXAMPLE=
ifneq ($(DUCKDB_WASM_PLATFORM),)
	TARGET_INFO=--target $(TARGET) --package excel_wasm
else
	TARGET_INFO+=--package excel
endif

LOCAL_TEST_RUNNER=$(PYTHON_BIN) scripts/run_sql_tests.py --duckdb-source $(DUCKDB_SOURCE_DIR) --duckdb-build $(DUCKDB_BUILD_DIR)

configure: venv platform extension_version

debug: build_extension_library_debug build_extension_with_metadata_debug
release: build_extension_library_release build_extension_with_metadata_release

test: test_debug
test_debug: test_local_debug
test_release: test_local_release

ifeq ($(SKIP_TESTS),1)
test_local_debug test_local_release: tests_skipped
else
test_local_debug:
	$(LOCAL_TEST_RUNNER) --extension build/debug/$(EXTENSION_FILENAME)

test_local_release:
	$(LOCAL_TEST_RUNNER) --extension build/release/$(EXTENSION_FILENAME)
endif

clean: clean_build clean_rust
clean_all: clean_configure clean
