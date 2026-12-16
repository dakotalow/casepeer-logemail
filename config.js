/*
 * config.js - the add-in's settings. Nothing here is secret: an app's client id
 * and the tenant id are public identifiers, not passwords.
 *
 * Fill in the two ids below from the "CASEpeer Outlook Add-in" app
 * registration (README: "Attachments"). Left as placeholders, the add-in still
 * works but can only attach the original email whole, not its documents one
 * by one.
 */
window.CASEPEER_CONFIG = {
  clientId: "ENTRA_CLIENT_ID",
  tenantId: "ENTRA_TENANT_ID",

  // Subject tag added to outgoing mail: "[DCL-1234567]". Must match TAG_PREFIX
  // in apps/casepeer-autofile/case_matcher.py.
  tagPrefix: "DCL"
};
