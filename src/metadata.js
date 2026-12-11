export const EXPORTER_VERSION = "3.1.4";
export const PRODUCT_NAME = "ISC4 Chat Exporter";

export const USERSCRIPT_HEADER = `// ==UserScript==
// @name         ISC4 Chat Exporter - M365 compatibility
// @namespace    https://github.com/ngayhomay/isc4-chat-exporter
// @version      ${EXPORTER_VERSION}
// @description  Copilot backup with HTML, Markdown, API logs and offline import. Selected delete uses two confirmations; prune uses one Accept without content review or backup. Native server history restore is not implemented.
// @author       minh8356
// @license      MIT
// @match        https://m365.cloud.microsoft/*
// @match        https://copilot.cloud.microsoft/*
// @match        https://m365.microsoft.com/*
// @match        https://microsoft365.com/chat*
// @match        https://www.microsoft365.com/chat*
// @match        https://microsoft365.com/*/chat*
// @match        https://www.microsoft365.com/*/chat*
// @run-at       document-start
// @grant        none
// @sandbox      raw
// @noframes
// ==/UserScript==`;
