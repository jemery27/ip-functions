/* global document, fetch, HTMLElement, HTMLInputElement, Office, OfficeRuntime */

/*
 * The task pane: tool buttons, the ipinfo token setting, and a function list built from functions.json
 * (so it always matches what Excel registered).
 */

import {
  runConvert,
  runFillAddresses,
  runFillSubnets,
  runSort,
  runUndo,
  showStatus,
} from "../commands/actions.ts";
import { IPINFO_TOKEN_KEY } from "../lib/settings.ts";

function el<T extends HTMLElement>(id: string): T {
  return document.getElementById(id) as T;
}

Office.onReady(() => {
  el("sideload-msg").hidden = true;
  el("app-body").hidden = false;

  el("btn-sort").onclick = () => runSort();
  el("btn-fill").onclick = () => runFillAddresses();
  el("btn-fill-subnets").onclick = () => runFillSubnets();
  el("btn-convert").onclick = () => runConvert();
  el("btn-undo").onclick = () => runUndo();

  setupTokenSetting();
  loadFunctionList();
});

// ---------------------------------------------------------------------------------------------
// ipinfo token

async function setupTokenSetting(): Promise<void> {
  const input = el<HTMLInputElement>("ipinfo-token");
  try {
    const saved = await OfficeRuntime.storage.getItem(IPINFO_TOKEN_KEY);
    input.value = saved || "";
  } catch {
    // Storage unavailable: leave the box empty.
  }
  el("btn-save-token").onclick = async () => {
    const token = input.value.trim();
    if (token) {
      await OfficeRuntime.storage.setItem(IPINFO_TOKEN_KEY, token);
      showStatus("ipinfo token saved. Recalculate (Ctrl+Alt+F9) to refresh IP.INFO cells.", "ok");
    } else {
      await OfficeRuntime.storage.removeItem(IPINFO_TOKEN_KEY);
      showStatus("ipinfo token cleared.", "info");
    }
  };
  el("btn-clear-token").onclick = async () => {
    input.value = "";
    await OfficeRuntime.storage.removeItem(IPINFO_TOKEN_KEY);
    showStatus("ipinfo token cleared.", "info");
  };
}

// ---------------------------------------------------------------------------------------------
// Function list

interface FunctionParam {
  name: string;
  description?: string;
  optional?: boolean;
}

interface FunctionInfo {
  name: string;
  description?: string;
  parameters?: FunctionParam[];
}

async function loadFunctionList(): Promise<void> {
  const list = el("function-list");
  let functions: FunctionInfo[];
  try {
    const response = await fetch("functions.json");
    functions = (await response.json()).functions;
  } catch {
    list.textContent = "Couldn't load the function list.";
    return;
  }
  functions.sort((a, b) => a.name.localeCompare(b.name));

  list.textContent = "";
  const items = functions.map((fn) => {
    const item = document.createElement("div");
    item.className = "fn";

    const params = fn.parameters || [];
    const sig = document.createElement("div");
    sig.className = "fn-sig";
    sig.textContent = `IP.${fn.name}(${params.map((p) => (p.optional ? `[${p.name}]` : p.name)).join(", ")})`;
    item.appendChild(sig);

    const desc = document.createElement("div");
    desc.className = "fn-desc";
    desc.textContent = fn.description || "";
    item.appendChild(desc);

    if (params.length > 0) {
      const ul = document.createElement("ul");
      ul.className = "fn-params";
      for (const p of params) {
        const li = document.createElement("li");
        li.textContent = `${p.name}: ${p.description || ""}`;
        ul.appendChild(li);
      }
      item.appendChild(ul);
    }

    list.appendChild(item);
    return { item, text: `${fn.name} ${fn.description || ""}`.toLowerCase() };
  });

  el<HTMLInputElement>("function-filter").oninput = (e) => {
    const q = (e.target as HTMLInputElement).value.trim().toLowerCase();
    for (const { item, text } of items) item.hidden = q !== "" && text.indexOf(q) === -1;
  };
}
