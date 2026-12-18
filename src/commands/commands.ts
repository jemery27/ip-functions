/* global Office */

/*
 * Connects the ribbon buttons in manifest.xml (<FunctionName>) to the actions in actions.ts.
 * In the shared runtime this runs in the same page as the task pane and the custom functions.
 */

import { runConvert, runFillAddresses, runFillSubnets, runSort, runUndo } from "./actions.ts";

function command(action: () => Promise<void>) {
  return async (event: Office.AddinCommands.Event) => {
    try {
      await action();
    } finally {
      event.completed(); // Office waits for this before the button can be used again
    }
  };
}

Office.actions.associate("ipSort", command(runSort));
Office.actions.associate("ipFillAddresses", command(runFillAddresses));
Office.actions.associate("ipFillSubnets", command(runFillSubnets));
Office.actions.associate("ipConvert", command(runConvert));
Office.actions.associate("ipUndo", command(runUndo));
