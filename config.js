// Family Budget phone app configuration.
// Nothing in here is secret: the client ID of a single-page app is a public identifier.
// See README.md for how to register the app and fill these in.

export const CONFIG = {
  // Application (client) ID from Microsoft Entra "App registrations".
  // While this is left as the placeholder, the app runs in MOCK MODE with fictional data.
  clientId: "485bd901-ca0b-42a3-8e6c-1db31ae0cf1a",

  // Must exactly match a "Single-page application" redirect URI in the app registration.
  // null = use the folder this app is served from, e.g. "https://you.github.io/family-budget/"
  // or "http://localhost:8000/".
  redirectUri: null,

  // Personal Microsoft accounts (outlook.com / hotmail / live) only.
  authority: "https://login.microsoftonline.com/consumers",

  // Delegated Graph permissions. Per SPEC.md: nothing else.
  scopes: ["Files.ReadWrite", "User.Read"],

  // MSAL.js from Microsoft's official CDN, pinned, with Subresource Integrity.
  // (2.38.2 is the newest build Microsoft publishes on alcdn.msauth.net.)
  msalUrl: "https://alcdn.msauth.net/browser/2.38.2/js/msal-browser.min.js",
  msalIntegrity: "sha384-hhkHFODse2T75wPL7oJ0RZ+0CgRa74LNPhgx6wO6DMNEhU3/fSbTZdVzxsgyUelp",

  // OneDrive folder shared with the PC bridge (SPEC.md "PhoneSync folder layout").
  phoneSyncPath: "/Family Budget/PhoneSync",

  users: ["Dina", "Justin"],

  // Largest CSV the app will upload with a simple Graph PUT.
  maxCsvBytes: 4 * 1024 * 1024,
};

export const APP_VERSION = "1.2.0";
export const PLACEHOLDER_CLIENT_ID = "YOUR-CLIENT-ID-HERE";
