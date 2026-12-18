// Stand-ins for powershell.exe: POSIX scripts that take the same argv as export-slides.ps1
// and print the same JSON lines. They never reach PowerPoint. Shared by the pptx tests.
const fs = require("fs");
const path = require("path");

// Parses -In/-Out/-Cleanup/-Sweep/-Work like the real script. -Cleanup only logs and exits.
// -Sweep logs; with FAKE_SWEEP_MARK=1 it marks every unfinished run in the work folder as
// handled (ended=1), as the real script does for orphans whose PowerShell is gone.
// FAKE_ARGV: the arguments, one per line. FAKE_OWNER: a copy of the out folder's owner file.
const ARGS = `OUT=""; IN=""; WORK=""; CLEANUP=0; SWEEP=0
[ -n "$FAKE_ARGV" ] && printf '%s\\n' "$@" > "$FAKE_ARGV"
for ((a=1;a<=$#;a++)); do
  case "\${!a}" in
    -Out) b=$((a+1)); OUT="\${!b}";;
    -In) b=$((a+1)); IN="\${!b}";;
    -Work) b=$((a+1)); WORK="\${!b}";;
    -Cleanup) CLEANUP=1;;
    -Sweep) SWEEP=1;;
  esac
done
OUT=$(printf "%s" "$OUT" | tr '\\\\' '/')
IN=$(printf "%s" "$IN" | tr '\\\\' '/')
WORK=$(printf "%s" "$WORK" | tr '\\\\' '/')
if [ "$SWEEP" = 1 ]; then
  [ -n "$FAKE_CLEANUP_LOG" ] && echo "sweep work=$WORK" >> "$FAKE_CLEANUP_LOG"
  if [ "\${FAKE_SWEEP_MARK:-0}" = 1 ]; then
    for st in "$WORK"/out-*/state.txt; do [ -f "$st" ] && echo "ended=1" >> "$st"; done
  fi
  exit 0
fi
[ -n "$FAKE_OWNER" ] && [ -f "$OUT/owner.txt" ] && cp "$OUT/owner.txt" "$FAKE_OWNER"
if [ "$CLEANUP" = 1 ]; then
  if [ -n "$FAKE_CLEANUP_LOG" ]; then
    if [ -d "$OUT" ]; then E=1; else E=0; fi
    if [ -f "$IN" ]; then D=1; else D=0; fi
    echo "cleanup outExists=$E deckExists=$D" >> "$FAKE_CLEANUP_LOG"
  fi
  exit 0
fi
[ -n "$FAKE_LOG" ] && echo spawned >> "$FAKE_LOG"
mkdir -p "$OUT"
`;

const FAKES = {
  // Prints info, then one slide per FAKE_DELAY, honouring cancel.flag like the real script.
  // FAKE_FAIL_AT=k: report an error instead of slide k. FAKE_OPEN_DELAY: sleep before info
  // (PowerPoint busy in Presentations.Open, where the flag is not checked).
  // Each slide's thumb line comes first, as in the real script; FAKE_NO_THUMB_AT=k leaves out slide k's.
  // FAKE_DONE: a file written when the script reaches its end (its "finally").
  ok: `#!/bin/bash\n${ARGS}trap '[ -n "$FAKE_DONE" ] && echo done >> "$FAKE_DONE"' EXIT
sleep "\${FAKE_OPEN_DELAY:-0}"
N=\${FAKE_SLIDES:-3}
echo "{\\"type\\":\\"info\\",\\"count\\":$N,\\"width\\":1920,\\"height\\":1080}"
for ((i=1;i<=N;i++)); do
  if [ -e "$OUT/cancel.flag" ]; then echo '{"type":"cancelled"}'; exit 0; fi
  if [ "\${FAKE_FAIL_AT:-0}" = "$i" ]; then echo '{"type":"error","code":"","message":"boom"}'; exit 1; fi
  sleep "\${FAKE_DELAY:-0}"
  printf 'x' > "$OUT/slide$i.png"
  if [ "\${FAKE_NO_THUMB_AT:-0}" != "$i" ]; then
    printf 't' > "$OUT/thumb$i.png"
    echo "{\\"type\\":\\"thumb\\",\\"index\\":$i,\\"file\\":\\"thumb$i.png\\"}"
  fi
  echo "{\\"type\\":\\"slide\\",\\"index\\":$i,\\"file\\":\\"slide$i.png\\",\\"hidden\\":false,\\"notes\\":\\"n$i\\"}"
done
exit 0
`,
  // Waits FAKE_LOCK_DELAY for the export lock, prints "locked", then waits FAKE_OPEN_DELAY before info.
  lockedLate: `#!/bin/bash\n${ARGS}sleep "\${FAKE_LOCK_DELAY:-0}"
echo '{"type":"locked"}'
sleep "\${FAKE_OPEN_DELAY:-0}"
echo '{"type":"info","count":1,"width":1920,"height":1080}'
printf 'x' > "$OUT/slide1.png"; printf 't' > "$OUT/thumb1.png"
echo '{"type":"thumb","index":1,"file":"thumb1.png"}'
echo '{"type":"slide","index":1,"file":"slide1.png","hidden":false,"notes":""}'
exit 0
`,
  // Prints info, then keeps a grandchild holding stdout open, so only a forced settle ends the run.
  hangPipe: `#!/bin/bash\n${ARGS}echo '{"type":"info","count":2,"width":1920,"height":1080}'
sleep 60 &
echo $! > "$FAKE_PID"
wait
`,
  // Three slides at once, then a grandchild holds stdout open (deadline settle with callbacks queued).
  slidesThenHang: `#!/bin/bash\n${ARGS}echo '{"type":"info","count":3,"width":1920,"height":1080}'
for i in 1 2 3; do printf 'x' > "$OUT/slide$i.png"; printf 't' > "$OUT/thumb$i.png"; echo "{\\"type\\":\\"thumb\\",\\"index\\":$i,\\"file\\":\\"thumb$i.png\\"}"; echo "{\\"type\\":\\"slide\\",\\"index\\":$i,\\"file\\":\\"slide$i.png\\",\\"hidden\\":false,\\"notes\\":\\"\\"}"; done
sleep 60 &
echo $! > "$FAKE_PID"
wait
`,
  // Replaces itself with sleep, so a kill ends the process and its pipes close normally.
  hangExec: `#!/bin/bash\n${ARGS}exec sleep 60\n`,
  // PowerPoint would not take AutomationSecurity = 3, so the real script stops before it opens the deck.
  macroGuard: `#!/bin/bash\n${ARGS}echo '{"type":"error","code":"macro-guard","message":"PowerPoint could not be set to keep macros off, so the deck was not opened."}'
exit 1
`,
  // PowerPoint missing.
  notInstalled: `#!/bin/bash\n${ARGS}echo '{"type":"error","code":"not-installed","message":"Microsoft PowerPoint is not installed."}'
exit 1
`,
  // Any command fails (used for "Edit in PowerPoint").
  fail: `#!/bin/bash\nexit 1\n`,
};

/** Write the fakes into `dir` and return their paths by name. */
function writeFakes(dir) {
  const paths = {};
  for (const [name, body] of Object.entries(FAKES)) {
    const p = path.join(dir, `fake-${name}.sh`);
    fs.writeFileSync(p, body, { mode: 0o755 });
    paths[name] = p;
  }
  return paths;
}

function withEnv(vars, fn) {
  const saved = {};
  for (const k of Object.keys(vars)) {
    saved[k] = process.env[k];
    if (vars[k] === undefined) delete process.env[k];
    else process.env[k] = vars[k];
  }
  const restore = () => {
    for (const k of Object.keys(saved)) {
      if (saved[k] === undefined) delete process.env[k];
      else process.env[k] = saved[k];
    }
  };
  return Promise.resolve().then(fn).finally(restore);
}

const lines = (file) => (fs.existsSync(file) ? fs.readFileSync(file, "utf8").trim().split("\n").filter(Boolean) : []);
const sleep = (ms) => new Promise((r) => setTimeout(r, ms));

/** A listener that records what a panel would receive. */
function recorder() {
  const events = [];
  let resolveEnd;
  const ended = new Promise((r) => (resolveEnd = r));
  const rec = {
    events,
    ended,
    start: (info) => events.push({ type: "start", ...info }),
    slide: (s) => events.push({ type: "slide", ...s }),
    notice: (message) => events.push({ type: "notice", message }),
    done: (r) => {
      events.push({ type: "done", ...r });
      resolveEnd("done");
    },
    fail: (err, outline) => {
      events.push({ type: "fail", err, outline });
      resolveEnd("fail");
    },
    slides: () => events.filter((e) => e.type === "slide"),
  };
  return rec;
}

// The smallest deck checkPackage passes: a readable zip with a presentation part and no
// relationships to outside files. (Eight bytes of zip header used to do; a package the
// check cannot read is now kept from PowerPoint.)
const { zipSync, strToU8 } = require("fflate");
const PLAIN_DECK = zipSync({
  "ppt/presentation.xml": strToU8('<p:presentation xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:sldIdLst/></p:presentation>'),
});

module.exports = { writeFakes, withEnv, lines, sleep, recorder, PLAIN_DECK };
