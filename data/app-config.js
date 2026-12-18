/* ------------------------------------------------------------------
   Deployment settings. This is the only file you edit after handover.

   Paste the "HTTP POST URL" shown on each Power Automate trigger.
   An empty string means the app runs entirely on the device.

   Keep flowContentType as text/plain. It makes the browser send a
   "simple" request, so no CORS preflight is issued — the Power
   Automate request trigger does not answer preflight OPTIONS calls.
   The flow reads the body with json(triggerBody()), so the text/plain
   header costs nothing.

   WARNING — these must be the PM flows, not the Site Survey ones.
   The two apps share a SharePoint site and a sign-in, but their
   visits and surveys live in separate lists. Pointing flowUrl at the
   Site Survey submit flow would write PM checklists into SiteSurveys.
------------------------------------------------------------------ */
const APP_CONFIG = {
  /* Flow 1, POST — writes the PMVisits row and the photographs.
     Paste the URL of the imported "PM 1 Submit visit". */
  flowUrl: 'https://default000090a2d8654861ba6937e8e47451.72.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/12/workflows/a884211338394969b4f73161e1172143/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=cakwP_yGvAeyv4tO-S69R1dABwA9sugLmEjC1VnGlrM',

  /* Flow 2, GET — reads PM visits back, scoped to the signed-in role.
     Paste the URL of the imported "PM 2 List visits". Leave empty and
     "My PM visits" shows only what is on this device. */
  listUrl: 'https://default000090a2d8654861ba6937e8e47451.72.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/14/workflows/05e8b6beb8444de5b86ffed08e50393e/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=ci8zE0jCKmnIRDgzaB3l_N18WKA66DO4K8rnYSnBRiI',

  /* Flow 3, GET — returns one visit's photographs from the PMVisitPhotos
     library, so every user allowed to see a visit sees its photos in the
     report, not only the engineer whose phone took them. Paste the URL
     of the imported "PM 3 Get photos". Leave empty and reports show only
     photos held on this device. */
  photoUrl: 'https://default000090a2d8654861ba6937e8e47451.72.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/18/workflows/1251d981d0174daebf77b18a3344fd84/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=LAyvDox02p4_xsDkDmK14BmCjWBYjwK8bp58qMieqDs',   // <<< PASTE the HTTP URL of "PM 3 Get photos" between the quotes

  /* Sign-in. This is the EXISTING Site Survey auth flow and it is
     deliberately unchanged: both apps check the same employee code and
     password against the same SiteSurveyUsers list, which is what gives
     one set of credentials across the two. There is no separate PM auth
     flow to import. Leave empty and sign-in falls back to the list
     bundled in user-master.js. */
  authUrl: 'https://8549b42c711be8948675eefb5cf215.dd.environment.api.powerplatform.com:443/powerautomate/automations/direct/cu/22/workflows/1c4984a6a3484bf499c8c8f3fb3a536c/triggers/manual/paths/invoke?api-version=1&sp=%2Ftriggers%2Fmanual%2Frun&sv=1.0&sig=Yg6ONN-f9WPF42CzD4Qcki0znM-B-prrFTzR1piAbx0',

  flowContentType: 'text/plain;charset=UTF-8'
};
