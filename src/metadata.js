export const EXPORTER_VERSION = "2.3.0";

export const USERSCRIPT_HEADER = `// ==UserScript==
// @name         M365 Copilot Exporter
// @namespace    ganyuke
// @version      ${EXPORTER_VERSION}
// @description  Copilot backup with HTML, Markdown, API logs and offline import. Selected delete uses two confirmations; prune uses one Accept without content review or backup. Native server history restore is not implemented.
// @author       ganyuke; Tim Moss; custom merged maintenance
// @license      MIT
// @match        https://m365.cloud.microsoft/*
// @match        https://copilot.cloud.microsoft/*
// @match        https://microsoft365.com/chat*
// @match        https://www.microsoft365.com/chat*
// @match        https://microsoft365.com/*/chat*
// @match        https://www.microsoft365.com/*/chat*
// @run-at       document-start
// @grant        none
// @sandbox      raw
// @noframes
// ==/UserScript==`;
