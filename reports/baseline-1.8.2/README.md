# Stage 4 baseline (excel4node 1.8.2, unchanged code, original lockfile)

Reference results recorded before the 2.0.0 changes, kept for comparison.

- test-node22.txt / test-node24.txt : `npm test` - 292/292 assertions pass on Node 22.21.0 and Node 24.22.3
  (Node 24 prints DEP0176 fs.R_OK deprecation warning)
- cover-node24.txt : nyc coverage - statements 65.8%, branches 50.1%, functions 61.9%, lines 65.9%
- audit.txt : npm audit unavailable (mirror returns 405)
- sample-baseline.xlsx : output of sample.js; valid for Office2007 and Microsoft365 (OOXML SDK)
