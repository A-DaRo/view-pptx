# view-pptx: `view-pptx deck.pptx...` starts one Windows VM per deck in the background (a
# transient systemd user unit; log: view-pptx-log), opens the deck in PowerPoint as a slide show
# and exits when the show ends (Esc). QEMU runs only while a deck is open, on a throwaway overlay
# over a read-only golden image. Images and the saved RAM state live in ~/.local/share/view-pptx,
# never in the Nix store.
{ lib, runCommand, stdenv, writeShellApplication, symlinkJoin, python3, qemu_kvm, zstd, xorriso
, coreutils, virtio-win, wrapGAppsHook3, gobject-introspection, gtk3, spice-gtk, gst_all_1 }:
let
  # Tools CD content: the guest scripts (CRLF line endings for cmd.exe) and only the virtio-win
  # guest tools installer, not the whole virtio-win tree.
  guestFiles = runCommand "view-pptx-guest" { } ''
    mkdir -p $out
    for f in ${./guest}/*; do
      sed 's/\r*$/\r/' "$f" > "$out/$(basename "$f")"
    done
    cp ${virtio-win}/virtio-win-guest-tools.exe $out/
  '';

  pythonGi = python3.withPackages (p: [ p.pygobject3 ]);

  # A bare SPICE window (spice-gtk through PyGObject): no menu, tool or status bar and no
  # keyboard grab; the guest follows the window size.
  viewer = stdenv.mkDerivation {
    name = "view-pptx-viewer";
    dontUnpack = true;
    nativeBuildInputs = [ wrapGAppsHook3 gobject-introspection ];
    # The GStreamer typelibs: SpiceClientGLib imports GstBase/GstApp through introspection.
    buildInputs = [ gtk3 spice-gtk gst_all_1.gstreamer gst_all_1.gst-plugins-base pythonGi ];
    installPhase = ''
      install -Dm755 ${./viewer.py} $out/bin/view-pptx-viewer
      sed -i '1i #!${pythonGi}/bin/python3 -I' $out/bin/view-pptx-viewer
    '';
  };

  mk = name: mode: writeShellApplication {
    inherit name;
    runtimeInputs = [ qemu_kvm zstd xorriso coreutils viewer ];
    text = ''
      export VIEW_PPTX_GUEST=${guestFiles}
      exec ${python3}/bin/python3 -I ${./view_pptx.py} ${mode} "$@"
    '';
  };

  # Follow the sessions' output (each deck runs as a view-pptx-*.service, lines carry the deck's
  # name). Without arguments: the last 200 lines of this boot, then follow.
  log = writeShellApplication {
    name = "view-pptx-log";
    text = ''
      if [ $# -eq 0 ]; then set -- -b -n 200 -f; fi
      exec journalctl --user -t view-pptx -o short-precise "$@"
    '';
  };
in
symlinkJoin {
  name = "view-pptx";
  paths = [ (mk "view-pptx" "run") (mk "view-pptx-setup" "setup") log ];
  meta = {
    description = "Show PowerPoint decks in ephemeral Windows VMs";
    platforms = [ "x86_64-linux" ];
    mainProgram = "view-pptx";
  };
}
