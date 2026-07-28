# Modeling the Traffic Camera Recorder & Compiler

A discrete-event Monte Carlo simulation, built in Excel/VBA, of a traffic-camera
recorder program across three design versions. The simulation was the final
project for a Modeling & Simulations course, and it exists to answer a real
engineering question about a program I actually run: **did each version of the
recorder make a meaningful improvement, and could the design be tuned further?**

The recorder itself polls 35 public traffic cameras and compiles their images
into daily videos. This repository models that recorder — it does not run the
cameras. The production recorder/compiler lives in a
[separate repository](https://github.com/coleseven/Traffic-Camera-Recorder-and-Compiler).

---

## The problem

The recorder has gone through two shipped versions and a proposed third:

- **V1 — parallel:** 35 cameras each polled on their own thread every ~3 seconds.
  Simple, but it produced a large traffic spike on every poll and captured a lot
  of duplicate images.
- **V2 — grouped / phase-offset:** cameras split into groups; within a group each
  camera polls at a small offset from the one before it, spreading the load out
  over time.
- **V3 — conditional GET (proposed):** V2 plus a conditional `GET` so a re-poll
  that returns an unchanged image is not downloaded again.

Rather than ship V3 blind, I simulated all three versions to measure whether the
changes were actually worth it.

---

## Model

Each version is a discrete-event model driven by two triangular distributions
fit from data I collected off the live cameras: **inter-post time** (how often a
camera posts a new image) and **image size**.

| Version | Model |
|---|---|
| **V1** | Image posted (triangular) → program polls every interval → image downloads (size triangular) → re-poll or next image posts |
| **V2** | Image posted → first camera in group polls & downloads → each subsequent camera polls at offset `phi` → re-poll or next image |
| **V3** | Same as V2, but a re-poll of an unchanged image is a duplicate and is **not** downloaded |

The V2/V3 phase offset is computed as `delta = poll_interval / cameras_per_group`,
and camera *j* in a group polls at `phi = (j - 1) * delta`.

### Metrics

| Metric | Definition |
|---|---|
| Capture Efficiency | captured images / images posted |
| Duplicate Rate | duplicate images / total polls |
| Poll Efficiency | captured images / total polls |
| Bytes per Capture | total bytes / captured images |
| Waste Factor | total polls / captured images |

Plus a **bytes-downloaded-over-time** series used to visualize traffic burstiness.

---

## Results

Run of 100 posted images per camera; metrics are stable at this sample size.

| Metric | V1 | V2 | V3 |
|---|---:|---:|---:|
| Total polls | 6,598 | 6,654 | 6,708 |
| Total captured | 3,397 | 3,491 | 3,462 |
| Total duplicates | 3,201 | 3,163 | **0** |
| Total bytes | 1,216,806,668 | 1,227,018,115 | **637,447,774** |
| Images posted | 3,500 | 3,600 | 3,600 |
| Capture efficiency | 0.971 | 0.970 | 0.962 |
| Duplicate rate | 0.485 | 0.475 | **0.000** |
| Bytes per capture | 358,200 | 351,480 | **184,127** |
| Waste factor | 1.942 | 1.906 | 1.938 |

**Findings**

- **V1 → V2 flattened the traffic.** The bytes-over-time series drops from
  ~700,000-byte spikes every poll (V1) to a much smoother ~200,000-byte average
  (V2). That was the entire reason V2 exists — and it worked. The summary metrics
  are otherwise nearly identical (capture efficiency is ~0.01 lower for V2, a
  direct cost of the offset).
- **V2 → V3 roughly halved the data.** The conditional GET drove the duplicate
  rate from ~0.50 to 0 and cut total bytes downloaded from ~1.2 billion to
  ~600 million, with bytes-per-capture nearly halved. This confirms the proposed
  V3 change is worth building.
- **Tuning the offset (Hypothetical II):** following the rule
  `offset = poll_interval / cameras_per_group` keeps the simulation well-behaved;
  a group size of 4 (offset 0.75) worked best. No offset/group-size choice
  improved the headline metrics beyond that, but *violating* the rule makes V2
  noticeably worse (it degrades back toward V1's bursty behavior).

See [`docs/Modeling_Sims_Final_Writeup.pdf`](docs/Modeling_Sims_Final_Writeup.pdf)
for the full report with all figures.

---

## Repository structure

```
.
├── workbooks/          Runnable Excel workbooks (macro-enabled)
│   ├── V1.xlsm         Parallel model
│   ├── V2.xlsm         Grouped / phase-offset model
│   └── V3.xlsm         Conditional-GET model
├── src/                Exported VBA source (for reading & diffing)
│   ├── V1/Module2.bas
│   ├── V2/Module2.bas
│   └── V3/Module2.bas
├── docs/
│   └── Modeling_Sims_Final_Writeup.pdf
└── README.md
```

The `src/` `.bas` files are exported copies of the macros embedded in the
workbooks, kept in the repo so the simulation logic is readable and reviewable
without opening Excel. The workbooks in `workbooks/` are the source of truth.

---

## Running it

1. Open one of the workbooks in `workbooks/` in Excel (macros must be enabled).
2. Set inputs on the **Inputs** sheet — poll interval, image count, camera count,
   cameras per group (V2/V3), triangular-distribution parameters, and seed.
3. Use the buttons / run `RunMultiCamera` to generate a run.
4. Read the metrics table and charts (raw data, capture efficiency, duplicate
   rate, bytes-over-time).

### Key VBA routines

- `TriangularDist(a, m, b)` — one draw from a triangular distribution via inverse-CDF.
- `GenerateSingleCamera` / `GenerateSingleGroup` — builds one camera's (or group's) event table.
- `RunMultiCamera` — runs every camera/group and aggregates the metrics and traffic series.
- `SetUserSeed` — seeds the RNG for repeatable runs.

---

## Dependency note: BCNN add-in

This project was developed alongside the **Banks–Carson–Nelson–Nicol** (`BCNNvba.xla`)
simulation add-in from the *Discrete-Event System Simulation* textbook, which
informed the seeding approach. That add-in is third-party copyrighted material
and is **not redistributed here**. The workbooks in this repo do not depend on it
at runtime — they use VBA's built-in `Rnd` and the `TriangularDist` function above.

---

## Known limitations & future work

Taken from the writeup, these are the model's honest simplifications:

- **One shared distribution for all cameras.** Each real camera has its own
  "personality"; per-camera distributions would model the system more accurately.
- **Single image-size distribution.** Cameras differ in hardware (720p vs 1080p)
  and day/night traffic changes image size — this likely needs day and night
  distributions per camera.
- **Triangular may not be the best fit.** More collected data and distribution
  analysis would improve the input model.
- **Inputs reference hard-coded cells** rather than named ranges — a maintainability
  lesson learned the hard way while cleaning up the workbooks.
