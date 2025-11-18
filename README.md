# EasyBoot

EasyBoot is a small, no-frills utility (originally written for Windows XP) that pops up a compact menu of shutdown options so you can quickly log off, reboot, shut down or put the machine into standby/hibernate. It was designed to be tiny, fast and unobtrusive — the menu appears instantly and runs with minimal footprint.

![EasyBoot popup menu](./screenshot.png)

## Features
- Simple popup menu with common shutdown actions:
  - Log Off
  - Reboot
  - Shut Down
  - StandBy
  - Hibernate
- Toggleable option: Force Immediate Logout
  - When enabled, running applications are force-closed (no prompts to save).
  - Use with caution — unsaved work will be lost.
- Option: Rebuild Windows Icon Cache
  - Historically used to clear and reload shell icons (helpful on older systems).
  - Note: this option is obsolete on modern Windows (does not affect systems since Windows 8+).

## How it works
- EasyBoot simply displays a small menu and calls standard Win32 shutdown APIs to perform the requested action.
- For "Force Immediate Logout" the program sets the appropriate flags so apps are not given time to prompt/save (this will forcibly close programs).
- "Rebuild Windows Icon Cache" attempts to clear the shell's icon cache and trigger an icon reload — this was effective on earlier versions of Windows but is no-op on newer versions.

## Usage
- Run EasyBoot.exe to display the menu. It is intended to be run manually, pinned to a quick-launch area, or added to Startup/Taskbar shortcuts as you prefer.
- Select the desired action from the popup.
- Toggle "Force Immediate Logout" on or off by selecting it in the list before choosing a shutdown action.
- Toggle "Rebuild Windows Icon Cache" from the menu when needed on older systems.

## Compatibility
- Originally targeted Windows 2000/XP.
- Shutdown/reboot/logoff APIs used are standard Win32 and generally still work on later Windows versions; however:
  - Behavior for StandBy/Hibernate depends on hardware and the OS power configuration.
  - "Rebuild Windows Icon Cache" is obsolete since Windows 8 and newer; on modern systems it will do nothing.
- Tested best on Windows XP / Windows 7 era machines.

## Warning
- Force Immediate Logout will close running programs without saving. Use only when you are sure you do not need to save work.

## License
- MIT License.

## Credits
- Author: Ubehage