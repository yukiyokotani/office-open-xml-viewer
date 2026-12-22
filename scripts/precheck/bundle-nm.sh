# bundle-nm.sh WORKTREE COMMIT WASM_FROM OUT : unminified runtime bundle for profiling
set -e; W=$1; git -C $W checkout -q -f $2; (cd $W && pnpm install --offline --frozen-lockfile >/dev/null)
for f in docx xlsx pptx; do rm -rf $W/packages/$f/src/wasm; cp -r $3/packages/$f/src/wasm $W/packages/$f/src/wasm; done
rm -rf $W/dist; (cd $W && pnpm exec vite build --mode runtime --minify false > $4.log 2>&1); mkdir -p $4; mv $W/dist $4/dist; echo built $2
