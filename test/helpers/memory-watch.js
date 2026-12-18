"use strict";
// How far the memory of this process rises from a point on, on every system. Loaded by the
// new processes the hostile-file tests start, so each measures only itself.
//
// - On Linux, VmHWM in /proc/self/status: the peak of this process's own memory.
// - Elsewhere, process.resourceUsage().maxRSS, the same peak on Windows (PeakWorkingSetSize),
//   but only when it starts near the memory in use now: on Linux it keeps the peak of the
//   process this one was started from across exec, which hid a 160 MB rise behind an earlier
//   600 MB one, and another system might do the same.
// - Always, the memory in use (RSS) sampled every 2 ms by a thread of its own, which runs
//   while this process's main thread is busy (a reply taken in in one step).
// The rise is the largest of these, from the memory in use at the start.
const fs = require("fs");
const { Worker } = require("worker_threads");

const MB = 1024 * 1024;

function vmHwm() {
  try {
    const m = /VmHWM:\s+(\d+) kB/.exec(fs.readFileSync("/proc/self/status", "utf8"));
    return m ? Number(m[1]) * 1024 : undefined;
  } catch {
    return undefined;
  }
}

const maxRss = () => process.resourceUsage().maxRSS * 1024;

/** Starts watching; resolves once the sampler runs, with { how, peakGrewMb(), stop() }. */
async function watchMemory() {
  const most = new Float64Array(new SharedArrayBuffer(8));
  const sampler = new Worker(
    `const { workerData: most } = require("worker_threads");
     const look = () => { const r = process.memoryUsage.rss(); if (r > most[0]) most[0] = r; };
     setInterval(look, 2);
     look();
     require("worker_threads").parentPort.postMessage("on");`,
    { eval: true, workerData: most },
  );
  await new Promise((resolve) => sampler.once("message", resolve));
  sampler.unref();
  const rss0 = process.memoryUsage.rss();
  most[0] = rss0;
  const hwm0 = vmHwm();
  const maxUsable = hwm0 === undefined && maxRss() < rss0 + 64 * MB;
  return {
    how: [hwm0 !== undefined ? "VmHWM" : maxUsable ? "maxRSS" : undefined, "sampled RSS"].filter(Boolean).join(" and "),
    peakGrewMb() {
      let peak = Math.max(most[0], process.memoryUsage.rss());
      if (hwm0 !== undefined) peak = Math.max(peak, vmHwm());
      else if (maxUsable) peak = Math.max(peak, maxRss());
      return (peak - rss0) / MB;
    },
    stop() {
      return sampler.terminate();
    },
  };
}

module.exports = { watchMemory };
