/***************************************************************************************************
 * Webex SDK polyfills (for browser build)
 ***************************************************************************************************/
import { Buffer } from 'buffer';

(window as any).global = window; // ensures Node-style "global"
(window as any).process = (window as any).process || { env: { DEBUG: undefined } };
(window as any).Buffer = Buffer;
