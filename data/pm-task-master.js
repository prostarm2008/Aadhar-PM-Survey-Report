/* ------------------------------------------------------------------
   PREVENTIVE MAINTENANCE TASK MASTER

   The work an engineer is expected to carry out at an existing UPS
   installation, grouped the way it is actually done on site: the unit
   first, then the battery bank, then the electrical side, then the
   functional tests that prove the system still behaves correctly.

   Each task is recorded as Done / Not done / Not applicable, with a
   reason captured whenever one is Not done.
   `critical: true` marks an essential task. Leaving one Not done is
   raised as an observation and sets the UPS status to Attention
   Required, so the reason and a planned date are asked for.

   The BMS communication check and the individual module voltages used
   to sit here. They are readings, not work, so they moved to the
   battery BMS step.

   Add or retire tasks here; the form and the report follow.
------------------------------------------------------------------ */
const PM_TASK_MASTER = [
  { type:'group', item:'UPS unit' },
  { type:'task', item:'External cabinet cleaning and dust removal' },
  { type:'task', item:'Internal dust cleaning with blower', critical:true },
  { type:'task', item:'Cooling fan operation and noise check', critical:true },
  { type:'task', item:'Power terminal tightening (input, output, DC)', critical:true },
  { type:'task', item:'Display, LED indicators and metering check' },
  { type:'task', item:'UPS fault and event log reviewed' },

  { type:'group', item:'Battery bank' },
  { type:'task', item:'Inter-cell / inter-module connector tightening' },
  { type:'task', item:'Battery rack or cabinet cleaning' },
  { type:'task', item:'Battery backup / discharge test performed', critical:true },

  { type:'group', item:'Electrical and earthing' },
  { type:'task', item:'Input and output MCCB operation check', critical:true },
  { type:'task', item:'Earthing continuity and tightness check', critical:true },
  { type:'task', item:'Cable, lug and gland condition check' },

  { type:'group', item:'Functional tests' },
  { type:'task', item:'Mains fail and restore test', critical:true },
  { type:'task', item:'Bypass mode transfer test', critical:true }
];
