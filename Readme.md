# VB6 SysTray Control

A compact, stand-alone SysTray control for Visual Basic 6.0 that provides a small, reliable wrapper around the Windows shell notify icon functionality.
It was designed to be simple, fast and responsive and to be easy to drop into existing VB6 projects.

This repository bundles everything you need in one place:
- `SysTray.cls` — a class module that raises events and exposes the public API.
- `modSysTray.bas` — implementation code that interacts with the Windows API.
- `modGlobal.bas` — global declares and constants.
- `frmMain.frm` — an example form that demonstrates how to use the `SysTray` object.

## Requirements

- Visual Basic 6.0 (VB6). The project uses plain Win32 API calls — **GDI+ not supported.**
- Works on modern Windows versions; balloon/toast behavior may vary with OS policy.

## Quick overview

- Small, focused SysTray control implemented in VB6.
- Events for all mouse actions (including double-clicks and hover/leave).
- Simple properties to control the icon, tooltip and whether it is in the tray.
- Balloon tip support (timeout: 30 seconds).
- Several icons at once: one SysTray object per icon, on the same form or on different ones.
- The icon comes back by itself when Explorer restarts (after a crash, or when it is restarted by hand).

## Supported events

The `SysTray` class raises the following events:

- Event **MouseMove**()
- Event **LeftMouseDown**()
- Event **LeftMouseUp**()
- Event **LeftMouseDblClick**()
- Event **MiddleMouseDown**()
- Event **MiddleMouseUp**()
- Event **MiddleMouseDblClick**()
- Event **RightMouseDown**()
- Event **RightMouseUp**()
- Event **RightMouseDblClick**()
- Event **MouseHover**() — the mouse has rested on the icon for the system hover time (400 ms by default). Raised once each time the mouse comes over the icon.
- Event **MouseLeave**() — the mouse has left the icon (raised even if MouseHover was not).
- Event **BalloonTipClick**()
- Event **BalloonTipTimeout**()

You may create, remove or destroy SysTray objects inside these events.

Public properties (for user use)
- Property **Icon** (StdPicture)
  - Set this with `LoadPicture` or a `Picture` property from a PictureBox/Image, with or without `Set`.
  - The control converts the StdPicture to an HICON internally for the tray.
  - Setting it to `Nothing` removes the icon from the tray.
- Property **Tip** (String)
  - Tooltip text shown when hovering over the tray icon.
- Property **hWndParent** (Long)
  - The owner window handle. This MUST be set (for example, `Me.hWnd` from a form).
  - Set this before putting the icon into the tray. Changing it while the icon is in the tray moves the icon to the new window.
- Property **InTray** (Boolean)
  - `True` to add the icon to the tray; `False` to remove it.
  - Stays `False` if the icon could not be added (no `hWndParent`, no `Icon`, or Windows refused it).
  - Setting the object to `Nothing` also removes the icon.

Internal property (visible in the project but not for user code)
- Property TrayID (read-only) — the icon's unique ID, given by `modSysTray`.

Public methods
- **ShowBalloonTip** (Title As String, Text As String)
  - Pops up a balloon tip (timeout 30 seconds; Windows may use its own setting instead).
  - Note: actual appearance and behavior of notifications may differ on modern Windows (Action Center / Toasts).

Exposed internal function
- **DoThisEvent**()
  - Internal helper to cause the class to call a specific event. Not intended for regular user code.

## How to use it
Add the 3 files, **SysTray.cls**, **modSysTray.Bas**, **modGlobal.bas** to your project.

## Notes and Tips

Notes and tips
- **hWndParent** must be a valid window handle (Me.hWnd from a form or the handle of a hidden message window you create). If events do not fire, check hWndParent.
- Keep event handlers small and quick. If you need to perform long work, queue it or run it in a worker/background approach to keep UI responsive.
- Icon quality on high-DPI systems may vary; this implementation targets classic API behavior — if you want hi-DPI/alpha-blended icons, consider extending the project to use GDI+ (not included).
- Balloons/toasts: modern Windows may suppress or convert balloons into native notifications. Behavior is controlled by the shell and user settings.
- Multi-icon support: if you need multiple tray icons, create one SysTray object per icon. They may share one form.
- MouseHover and MouseLeave: Windows only reports mouse moves over a tray icon, so the class checks the cursor
  with a timer (every 100 ms) while the mouse is over the icon. On Windows 7 and later it uses the icon's exact
  position. On older Windows it can't get the position, so the mouse counts as gone when the cursor has moved
  without the tray reporting it; MouseLeave can then come up to 0.2 s late.
- Explorer restarts: Explorer sends the `TaskbarCreated` message to all top-level windows when it starts, and
  the class then adds its icons again. `hWndParent` must therefore be a top-level window (a form, not a control).
  The message is passed on to the form as well. If an icon can't be added again, its `InTray` becomes `False`.

## License

[MIT License](LICENSE)  
Copyright © Ubehage

---

## Credits

Created by Ubehage  

[GitHub Profile](https://github.com/Ubehage)


