# view-pptx

Show PowerPoint decks on Linux in real PowerPoint, each in its own throwaway Windows VM.

```
view-pptx talk.pptx other.pptx   # one VM and one window per deck; Esc ends the show
```

Each VM resumes in under a second from a saved RAM snapshot. It runs on a disposable overlay with
no network, and everything it wrote is deleted when the show ends. VMs share the unchanged guest
memory, so several decks can be open at once. Nothing runs while no deck is open.

## Requirements

- x86_64 Linux with KVM (`/dev/kvm` accessible to your user), Nix with flakes, systemd user
  session, PipeWire (audio). Wayland or X11.
- About 20 GiB free disk space under `~/.local/share/view-pptx`, and about 1–1.5 GiB of RAM per
  open deck.
- **A Tiny10 ISO** (a trimmed Windows 10 image): `https://archive.org/details/tiny-10-23-h2` (direct or torrent download links)
- Network access once, during the Windows setup (PowerPoint download).

## Install

As a flake input (Home Manager or NixOS):

```nix
inputs.view-pptx.url = "path:/home/you/Projects/view-pptx";   # or a git URL
# Home Manager:  imports = [ inputs.view-pptx.homeManagerModules.default ];
# NixOS:         imports = [ inputs.view-pptx.nixosModules.default ];
```

Or just for your user profile: `nix profile install .` from this directory.

This gives you `view-pptx`, `view-pptx-setup` and `view-pptx-log`.

## One-time Windows setup

1. Unpack the bundled files where the setup expects them: (download them yourself if I did not send you the zips, or send me a text)
   ```sh
   mkdir -p ~/.local/share/view-pptx
   unzip fonts.zip -d ~/.local/share/view-pptx   # Aptos, Calibri, Cambria
   unzip extra.zip -d ~/.local/share/view-pptx   # Office Deployment Tool
   ```
2. Install Windows into the golden image:
   ```sh
   view-pptx-setup install --iso tiny10.iso
   ```
   Install Windows with a **local account without a password** (needed for automatic logon).
3. In Windows, open the `VPTOOLS` CD and run, in an elevated PowerShell:
   ```powershell
   powershell -ExecutionPolicy Bypass -File D:\setup.ps1   # use the CD's drive letter
   ```
   This installs the guest tools, PowerPoint (in unlicensed viewer mode), the fonts, automatic
   logon and the slide-show task. Reboot once. Check that the desktop appears without a sign-in
   screen, then open PowerPoint once, dismiss any dialog and close it. **Shut Windows down.**
4. Save the snapshot that every deck starts from:
   ```sh
   view-pptx-setup capture
   ```
   Wait until the desktop has settled (a few minutes gives a smaller snapshot), then press Enter.
5. Check it: `view-pptx-setup status` should say the RAM template is valid.

Run `install` again later to change Windows (then `capture` again). Updating the flake's
nixpkgs (and therefore QEMU) also requires a new `capture`. Until then, decks cold-boot, which is
slower.

## Usage

| Command | |
|---|---|
| `view-pptx FILE...` | one background VM per deck (`.pptx .ppsx .pptm .ppsm .ppt .pps .potx`) |
| `view-pptx -f FILE` | the same in the foreground, log on the terminal |
| `view-pptx --list` / `--stop UNIT...` / `--stop --all` | running decks |
| `view-pptx-log` | follow the sessions' log |

In the window: **F5** toggles fullscreen, **Esc** ends the show, and closing the window kills
the VM.
