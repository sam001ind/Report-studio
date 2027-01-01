(function () {
  try {
    var isElectron =
      typeof window !== 'undefined' &&
      ((window.electronAPI && window.electronAPI.isDesktop) ||
        navigator.userAgent.indexOf('Electron') > -1);
    var isMac =
      /Mac|iPhone|iPod|iPad/i.test(navigator.platform) ||
      /Macintosh|Mac OS X/i.test(navigator.userAgent);
    if (isElectron && isMac) {
      document.documentElement.classList.add('is-electron-mac');
    }
  } catch {
    // Ignore environment detection errors
  }
})();
