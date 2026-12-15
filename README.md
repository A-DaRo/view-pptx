# view-pptx

Show PowerPoint decks on Linux in real PowerPoint, each in its own throwaway Windows VM.

```
view-pptx talk.pptx other.pptx   # one VM and one window per deck; Esc ends the show
view-pptx --pdf talk.pptx        # talk.pdf next to it, exported by PowerPoint itself; no window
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

You need `fonts.zip` (Aptos, Calibri, Cambria) and `extra.zip` (the Office Deployment Tool)
(download them yourself if I did not send you the zips, or send me a text).

1. Install Windows into the golden image; the zips are unpacked into `~/.local/share/view-pptx`
   for you:
   ```sh
   view-pptx-setup install --iso tiny10.iso --fonts fonts.zip --extra extra.zip
   ```
   Install Windows with a **local account without a password** (needed for automatic logon).
2. In Windows, open the `VPTOOLS` CD and double-click **`setup.cmd`** (allow it to make changes).
   It installs the guest tools, PowerPoint (in unlicensed viewer mode), the fonts, automatic logon
   and the slide-show task, then asks to shut Windows down. (Without double-clicking: run
   `powershell -ExecutionPolicy Bypass -File D:\setup.ps1` in an elevated PowerShell, with the
   CD's drive letter.)
3. Once Windows is off, `install` asks **Capture the snapshot now?** Press Enter. The capture
   boots Windows once more, which checks the automatic logon, starts PowerPoint once by itself
   and saves the snapshot that every deck starts from after a minute (Enter saves at once,
   `capture --wait SEC` changes the minute). You can also run it later: `view-pptx-setup capture`.
4. Check it: `view-pptx-setup status` should say the RAM template is valid.

**Unattended (beta):** `view-pptx-setup install --iso tiny10.iso --fonts fonts.zip --extra
extra.zip --unattended` does all of the above without a click. An answer file on a virtual USB
stick installs Windows onto the new, empty disk with the local account `user` (no password),
which runs `setup.ps1` at its first logon; Windows then shuts down and the snapshot is captured.
It takes 20–60 minutes, mostly the PowerPoint download. It only works when there is no golden
image yet, and it has been tried with the Tiny10 23H2 ISO (English) only.

### Changing Windows later

- `view-pptx-setup ps script.ps1...` runs PowerShell scripts in Windows as the logged-on user
  with administrator rights, with network (`--offline`: without), and shows their output here.
  Then it shuts Windows down and offers to capture. The window only shows what happens.
- `view-pptx-setup ps --setup` runs `setup.ps1` again from a fresh tools CD, for example after
  adding fonts to `~/.local/share/view-pptx/fonts`. Combine both: `ps --setup script.ps1`.
- `view-pptx-setup install` (without `--iso`) opens Windows with network for changes by hand;
  shut it down when done and it offers to capture.

Each of these makes the snapshot invalid until the next capture. Updating the flake's nixpkgs
(and therefore QEMU) also requires a new `capture`. Until then, decks cold-boot, which is slower.

## Usage

| Command | |
|---|---|
| `view-pptx FILE...` | one background VM per deck (`.pptx .ppsx .pptm .ppsm .ppt .pps .potx`) |
| `view-pptx -f FILE` | the same in the foreground, log on the terminal |
| `view-pptx --pdf [--hidden] [-o DIR\|FILE.pdf] FILE...` | save each deck as PDF (see below) |
| `view-pptx --list` / `--stop UNIT...` / `--stop --all` | running decks |
| `view-pptx-log` | follow the sessions' log |
| `view-pptx-setup status` | images, saved state, fonts and extra files |

In the window: **F5** toggles fullscreen, **Esc** ends the show, and closing the window kills
the VM.

### PDF export

`view-pptx --pdf FILE...` exports every deck in one VM without a window, with PowerPoint's own
PDF export (as File › Export: fonts embedded, links and bookmarks kept). Each PDF goes next to
its deck and replaces a PDF of the same name; `-o DIR` puts them into a directory instead, and
for one deck `-o NAME.pdf` names the file. Hidden slides are left out, as in PowerPoint;
`--hidden` includes them. It takes about 15 s for the first deck and a few seconds for each
further one. Password-protected decks are skipped. It works without a PowerPoint license.
