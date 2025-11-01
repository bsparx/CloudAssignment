// src/webparts/eventsManager/pnpjsConfig.ts

import { WebPartContext } from "@microsoft/sp-webpart-base";
import { spfi, SPFI, SPFx } from "@pnp/sp";
import "@pnp/sp/webs";
import "@pnp/sp/lists";
import "@pnp/sp/items";
import "@pnp/sp/batching";

// Change #1: Allow _sp to be null initially
let _sp: SPFI | null = null;

export const getSP = (context?: WebPartContext): SPFI => {
  if (context != null) {
    // Initialize the _sp object if a context is provided
    _sp = spfi().using(SPFx(context));
  }

  // Change #2: Add a check to ensure _sp is not null before returning
  if (_sp === null) {
    throw new Error("PnPjs context has not been initialized. Please call getSP with a WebPartContext first.");
  }

  return _sp;
};