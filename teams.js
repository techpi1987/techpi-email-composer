"use strict";
// In Teams, match its theme. In a normal browser this does nothing.
if (window.parent !== window && window.microsoftTeams) {
  const { app } = window.microsoftTeams;
  app.initialize().then(async () => {
    const context = await app.getContext();
    setTheme(context.app.theme !== "default");
    app.registerOnThemeChangeHandler(theme => setTheme(theme !== "default"));
  }).catch(() => {});
}
