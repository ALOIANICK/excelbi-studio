/* global Office */

Office.onReady(() => {
  // Commands runtime ready
});

function openFullscreenStudio(event: Office.AddinCommands.Event) {
  try {
    const url = new URL('index.html?view=studio&fullscreen=1', window.location.href).toString();
    Office.context.ui.displayDialogAsync(
      url,
      { height: 100, width: 100, displayInIframe: false },
      () => {
        event.completed();
      },
    );
  } catch {
    event.completed();
  }
}

Office.actions.associate('openFullscreenStudio', openFullscreenStudio);
