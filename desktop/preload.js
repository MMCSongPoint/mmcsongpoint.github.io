// What the web app can ask of the Windows app (window.SongPointDesktop). Everything else stays plain web.
const { contextBridge, ipcRenderer } = require('electron');
contextBridge.exposeInMainWorld('SongPointDesktop', {
  isDesktop: true,
  version: () => ipcRenderer.invoke('version'),
  // the screens connected to this computer, and which one the slideshow opens on
  screens: () => ipcRenderer.invoke('screens'),
  setProjector: id => ipcRenderer.invoke('set-projector', id),
  // keep the computer and projector from going to sleep while presenting
  keepAwake: on => ipcRenderer.invoke('keep-awake', !!on),
  // a laptop keeps presenting with its lid closed (on / off; no argument: just ask)
  lid: on => ipcRenderer.invoke('lid', on),
  // the signed-in person's church: the window, taskbar and desktop shortcut take its icon ('' = the neutral grey one)
  setChurch: id => ipcRenderer.invoke('church', String(id || '')),
  // put the keyboard (the clicker) inside a speaker's slides playing live on the projector
  focusLive: () => ipcRenderer.invoke('focus-live'),
  // the app's own window full screen, over the taskbar (on / off; null: just ask)
  setFull: on => ipcRenderer.invoke('full', on === undefined ? null : on),
  // a picture of what the projector shows ({ screen: PowerPoint's own window there, full: the pictures too, not just the check })
  capProj: o => ipcRenderer.invoke('cap-proj', o || {}),
});
