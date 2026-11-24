/* ------------------------------------------------------------------
   BATTERY INSPECTION MASTER

   Sections F and H of the UPS & Battery Bank checklist: things the
   engineer LOOKS AT and judges, as opposed to the activities in
   pm-task-master.js (work carried out) and the readings in the form
   (numbers taken off the BMS).

   Each line is recorded as OK / Not OK / N/A. "Not OK" asks for a
   remark, because an inspection finding with no description is not
   usable back at the office.

   Add or retire lines here; the form and the report follow.
------------------------------------------------------------------ */
const PM_INSPECTION_MASTER = [
  { group: 'physical', title: 'Battery physical inspection', items: [
    'Overall battery bank condition',
    'Battery cabinet / rack / enclosure condition',
    'Physical damage or deformation',
    'Swelling or bulging of modules',
    'Leakage or unusual smell',
    'Terminal condition (corrosion, looseness)',
    'Power cable and connector condition (incl. inter-module links)',
    'Cable insulation and routing',
    'Battery cabinet earthing connections',
    'Cabinet ventilation and cooling',
    'Dust, moisture or water ingress',
    'Abnormal heating or hotspots'
  ]},
  { group: 'safety', title: 'Battery safety and protection', items: [
    'DC isolator / battery breaker condition',
    'Fuse condition',
    'Overvoltage protection',
    'Undervoltage protection',
    'Overcurrent protection',
    'Over-temperature protection',
    'Emergency shutdown arrangement',
    'Fire detection system',
    'Fire suppression system (if installed)',
    'Active BMS alarms and fault log reviewed'
  ]}
];

/* Flattened once, so the form, the payload and the report all walk the
   same list in the same order and an index means the same thing
   everywhere. */
const PM_INSPECTION_ITEMS = PM_INSPECTION_MASTER.reduce(function (out, g) {
  g.items.forEach(function (item) { out.push({ group: g.group, item: item }); });
  return out;
}, []);
