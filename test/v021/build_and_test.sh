#!/bin/bash
# dùng: bash test/build_and_test.sh  (chạy từ thư mục v021)
export NODE_PATH="$(cd ../v018/deps/node_modules && pwd -W)"
(cd src && node tools/build.js --profile=universal --out=dist-t > ../joblogs/claude_distt.log 2>&1) || { tail -15 joblogs/claude_distt.log; exit 1; }
grep -iE "missing|warn|error|build ok" joblogs/claude_distt.log
node test/run_selftest.js src/dist-t > joblogs/claude_selftest.log 2>&1
grep -E "FAIL|DONE|KẸT|EXC" joblogs/claude_selftest.log | cut -c1-420
