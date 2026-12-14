### 2026.12.14

- Fix window and process cycling to follow the actual foreground window and preserve a stable order.
- Discover new windows immediately and retain live windows after temporarily denied activation.
- Skip disabled, non-activating, and cloaked windows, and restore minimized windows without blocking NVDA.
- Refresh the window list when reopened, preserve its selection, and validate window identities before acting.
- Close selected windows normally so applications can prompt to save work, and clean up dialogs and timers on reload.
