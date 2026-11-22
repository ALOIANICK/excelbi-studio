/* global Office */
import { openFullscreenDialog } from '../services/excelBridge';

Office.onReady(() => {
  // Commands runtime ready
});

function openFullscreenStudio(event: Office.AddinCommands.Event) {
  try {
    // Mantém o handler vivo enquanto o Dialog estiver aberto para servir as abas reais do Excel via ponte bidirecional!
    openFullscreenDialog(() => {
      event.completed();
    });
  } catch {
    event.completed();
  }
}

Office.actions.associate('openFullscreenStudio', openFullscreenStudio);
