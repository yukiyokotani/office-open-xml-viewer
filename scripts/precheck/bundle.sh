# bundle.sh REPO WORKTREE OUT COMMIT... : JS runtime bundle of each commit (dist + fonts); parsers come from the worktree's own cached build
set -e
R=$1 W=$2 O=$3; shift 3; T=$(cd $(dirname $0)/.. && pwd)
for c in "$@"; do
  [ -d $O/$c/dist ] && continue
  git -C $W checkout -q -f $c; (cd $W && pnpm install --offline --frozen-lockfile >/dev/null)
  for f in docx xlsx pptx; do rm -rf $W/packages/$f/src/wasm; cp -r $T/${WASM:-new}/packages/$f/src/wasm $W/packages/$f/src/wasm; done
  rm -rf $W/dist; (cd $W && pnpm build:runtime >$O/$c.log 2>&1) || { tail -5 $O/$c.log; continue; }
  mkdir -p $O/$c; mv $W/dist $O/$c/dist; echo built $c
done
