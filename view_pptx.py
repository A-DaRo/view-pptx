"""view-pptx: show presentations in PowerPoint, each in its own ephemeral Windows VM.

    view-pptx FILE...            one VM and one window per file, in the background; Esc ends it
    view-pptx -f FILE            the same in the foreground (output on the terminal)
    view-pptx --list             running presentations
    view-pptx --stop UNIT...|--all
    view-pptx-log [ARGS]         follow the sessions' log (journalctl --user -t view-pptx)
    view-pptx-setup install [--iso WIN.iso]
                                 boot the golden image with network and the tools CD (one-time setup)
    view-pptx-setup capture      cold-boot the golden image, save template.ram + device.state.zst
    view-pptx-setup status       show the image, the saved state and whether it is valid

Images live in ~/.local/share/view-pptx (never in the Nix store). Every VM works on a
throwaway qcow2 overlay over the read-only golden image and maps the read-only RAM template
copy-on-write, so unchanged guest memory exists once on the host for all VMs. The overlay, the
CD image and the sockets are deleted when QEMU exits. Nothing runs while no presentation is open.
"""
import base64
import hashlib
import json
import re
import os
import shutil
import signal
import socket
import stat
import subprocess
import sys
import tempfile
import threading
import time
from pathlib import Path

HOME = Path.home()
DATA = Path(os.environ.get("XDG_DATA_HOME", HOME / ".local/share")) / "view-pptx"
CACHE = Path(os.environ.get("XDG_CACHE_HOME", HOME / ".cache")) / "view-pptx"
RUNTIME = Path(os.environ.get("XDG_RUNTIME_DIR", "/tmp"))
GOLDEN = DATA / "golden.qcow2"
BASE = DATA / "capture.qcow2"           # disk at capture: overlay over golden (golden never runs unclean)
TEMPLATE = DATA / "template.ram"        # guest RAM at capture, mapped copy-on-write by every VM
DEVSTATE = DATA / "device.state.zst"    # CPU and device state only (x-ignore-shared)
TSTAMP = DATA / "template.stamp"
GUEST = Path(os.environ["VIEW_PPTX_GUEST"])  # setup.ps1, run.cmd, guest tools (Nix store)

MEM_MIB = 2048
CPUS = 2
# Pinned: a saved state only loads into the same machine type. It must exist in the packaged
# QEMU (`qemu-system-x86_64 -machine help`); changing it requires a new capture.
MACHINE = "pc-q35-11.1"
GOLDEN_SIZE = "40G"
GUEST_DIR = r"C:\view-pptx"
EXTS = (".pptx", ".ppsx", ".pptm", ".ppsm", ".ppt", ".pps", ".potx")
PREFIX = ""  # the deck's name in a session's log lines


def log(msg):
    print(f"view-pptx: {PREFIX}{msg}", file=sys.stderr, flush=True)


def die(msg):
    log(msg)
    sys.exit(1)


def tool(name):
    path = shutil.which(name)
    if not path:
        die(f"{name} not found on PATH")
    return os.path.realpath(path)


QEMU = tool("qemu-system-x86_64")
QEMU_IMG = tool("qemu-img")
ZSTD = tool("zstd")
XORRISO = tool("xorriso")
VIEWER = tool("view-pptx-viewer")  # bare spice-gtk window (viewer.py)


def machine_args(disk, rd, cache, mem=None):
    """Device model shared by `capture` and `run`. A saved state loads only into the same model,
    so the stamp is a hash of these arguments (with placeholder paths) and the QEMU binary.
    mem: a memory-backend-file object for the RAM template; None means anonymous RAM (the
    cold-boot fallback)."""
    machine = ["-machine", f"{MACHINE},accel=kvm"]
    if mem is not None:
        machine = ["-object", mem, "-machine", f"{MACHINE},accel=kvm,memory-backend=pc.ram"]
    return [
        QEMU, "-name", "view-pptx", "-nodefaults", "-no-user-config",
        *machine,
        "-cpu", "host,hv_relaxed,hv_vapic,hv_spinlocks=0x1fff,hv_time,hv_vpindex,hv_synic,hv_stimer",
        "-smp", str(CPUS), "-m", str(MEM_MIB),
        "-rtc", "base=localtime",
        "-device", "qxl-vga,id=video0,vgamem_mb=64",
        "-spice", f"unix=on,addr={rd}/spice.sock,disable-ticketing=on",
        "-display", "none",
        "-device", "virtio-serial-pci,id=vser",
        "-chardev", "spicevmc,id=vdagent,name=vdagent",
        "-device", "virtserialport,bus=vser.0,chardev=vdagent,name=com.redhat.spice.0",
        "-chardev", f"socket,id=qga,path={rd}/qga.sock,server=on,wait=off",
        "-device", "virtserialport,bus=vser.0,chardev=qga,name=org.qemu.guest_agent.0",
        "-qmp", f"unix:{rd}/qmp.sock,server=on,wait=off",
        "-device", "qemu-xhci,id=xhci", "-device", "usb-tablet,bus=xhci.0",
        "-audiodev", "pipewire,id=snd0,out.stream-name=view-pptx",
        "-device", "ich9-intel-hda", "-device", "hda-output,audiodev=snd0",
        "-drive", f"if=none,id=sys,file={disk},format=qcow2,cache={cache},discard=unmap",
        "-device", "ide-hd,drive=sys,bus=ide.0,bootindex=0",
        # Empty CD drive; each run inserts the presentation's ISO after the resume.
        "-drive", "if=none,id=cd,media=cdrom,readonly=on",
        "-device", "ide-cd,drive=cd,bus=ide.1,id=pptxcd",
        "-nic", "none",
    ]


def stamp(mem=None):
    return hashlib.sha256(json.dumps(machine_args("DISK", "RUN", "CACHE", mem)).encode()).hexdigest()


def _valid(files, stamp_file, mem):
    return all(f.exists() for f in files) and stamp_file.exists() and \
        stamp_file.read_text().strip() == stamp(mem)


def template_valid():
    return _valid((BASE, TEMPLATE, DEVSTATE), TSTAMP, "MEMORY")


def template_mem(path, shared):
    # Capture: shared, so the guest's RAM is the file itself. Run: private copy-on-write over the
    # read-only file; pages the guest never writes stay in the page cache, once for all VMs.
    mode = "share=on" if shared else "share=off,readonly=on,rom=off"
    return f"memory-backend-file,id=pc.ram,mem-path={path},size={MEM_MIB}M,{mode}"


def x_ignore_shared(qmp):
    # RAM in the shared backend is not sent in the migration stream (it is the template file).
    qmp.cmd("migrate-set-capabilities", capabilities=[{"capability": "x-ignore-shared", "state": True}])


def memory_mib(pid):
    out = {}
    try:
        for line in open(f"/proc/{pid}/smaps_rollup"):
            k, _, v = line.partition(":")
            if k in ("Rss", "Pss", "Private_Dirty", "Shared_Clean"):
                out[k] = int(v.split()[0]) // 1024
    except OSError:
        pass
    return " ".join(f"{k}={v}MiB" for k, v in out.items())


def sessions():
    """Running presentation units: [(unit, description)]."""
    r = subprocess.run(["systemctl", "--user", "list-units", "--type=service", "--state=active",
                        "--no-legend", "--plain", "view-pptx-*.service"], capture_output=True, text=True)
    rows = []
    for line in r.stdout.splitlines():
        parts = line.split(None, 4)
        if parts:
            rows.append((parts[0], parts[4] if len(parts) > 4 else ""))
    return rows


# ---------------------------------------------------------------- QMP and guest agent clients

class Qmp:
    def __init__(self, path, proc, timeout=30):
        deadline = time.monotonic() + timeout
        while True:
            if proc.poll() is not None:
                raise RuntimeError("QEMU exited before QMP came up")
            try:
                self.s = socket.socket(socket.AF_UNIX)
                self.s.connect(str(path))
                break
            except OSError:
                self.s.close()
                if time.monotonic() > deadline:
                    raise RuntimeError("QMP socket did not come up")
                time.sleep(0.02)
        self.s.settimeout(30)
        self.f = self.s.makefile("rwb")
        self._read()  # greeting
        self.cmd("qmp_capabilities")

    def _read(self):
        while True:
            line = self.f.readline()
            if not line:
                raise RuntimeError("QMP connection closed")
            msg = json.loads(line)
            if "event" not in msg:
                return msg

    def cmd(self, execute, **arguments):
        req = {"execute": execute}
        if arguments:
            req["arguments"] = arguments
        self.f.write(json.dumps(req).encode() + b"\n")
        self.f.flush()
        msg = self._read()
        if "error" in msg:
            raise RuntimeError(f"QMP {execute}: {msg['error'].get('desc')}")
        return msg.get("return")


class Qga:
    """QEMU guest agent over the virtio-serial chardev socket."""

    def __init__(self, path, alive=lambda: True):
        self.path = path
        self.alive = alive  # stop waiting as soon as QEMU is gone (window closed)
        self.s = None

    def _connect(self):
        if self.s:
            self.s.close()
        self.s = socket.socket(socket.AF_UNIX)
        self.s.connect(str(self.path))
        self.buf = b""

    def _recv_until(self, pred, timeout):
        self.s.settimeout(timeout)
        while not pred():
            chunk = self.s.recv(65536)
            if not chunk:
                raise ConnectionError("guest agent socket closed")
            self.buf += chunk

    def sync(self, timeout):
        """Wait until the agent answers; stale bytes are flushed by the 0xFF delimiter."""
        deadline = time.monotonic() + timeout
        while True:
            try:
                if self.s is None:
                    self._connect()
                token = int.from_bytes(os.urandom(4), "big") >> 1
                req = {"execute": "guest-sync-delimited", "arguments": {"id": token}}
                self.s.sendall(b"\xff" + json.dumps(req).encode() + b"\n")
                while True:
                    self._recv_until(lambda: b"\xff" in self.buf, 2)
                    self.buf = self.buf[self.buf.index(b"\xff") + 1:]
                    self._recv_until(lambda: b"\n" in self.buf, 2)
                    line, self.buf = self.buf.split(b"\n", 1)
                    try:
                        if json.loads(line).get("return") == token:
                            return
                    except ValueError:
                        pass
            except (OSError, ConnectionError):
                if self.s:
                    self.s.close()
                self.s = None
                if not self.alive():
                    raise RuntimeError("QEMU exited")
                if time.monotonic() > deadline:
                    raise RuntimeError("guest agent did not answer")
                time.sleep(0.5)

    def cmd(self, execute, timeout=30, **arguments):
        req = {"execute": execute}
        if arguments:
            req["arguments"] = arguments
        self.s.sendall(json.dumps(req).encode() + b"\n")
        while True:
            self._recv_until(lambda: b"\n" in self.buf, timeout)
            line, self.buf = self.buf.split(b"\n", 1)
            line = line.strip(b"\xff \r")
            if not line:
                continue
            msg = json.loads(line)
            if "error" in msg:
                raise RuntimeError(f"guest {execute}: {msg['error'].get('desc')}")
            return msg.get("return")

    def run(self, argv, timeout=30):
        """Run a program in the guest (session 0, no desktop); return (exitcode, stdout)."""
        pid = self.cmd("guest-exec", path=argv[0], arg=argv[1:], **{"capture-output": True})["pid"]
        deadline = time.monotonic() + timeout
        while True:
            st = self.cmd("guest-exec-status", pid=pid)
            if st.get("exited"):
                out = base64.b64decode(st.get("out-data", "")).decode(errors="replace")
                return st.get("exitcode", -1), out
            if time.monotonic() > deadline:
                raise RuntimeError(f"guest command timed out: {argv}")
            time.sleep(0.1)


CMD = r"C:\Windows\System32\cmd.exe"


def guest_script(name):
    """Helper scripts that setup.ps1 installs in C:\\view-pptx. guest-exec quotes arguments by
    MSVC rules, which cmd.exe does not follow, so the host only ever passes plain paths."""
    return [CMD, "/c", rf"{GUEST_DIR}\{name}"]


def wait_desktop(qga, timeout):
    """Agent up and the autologon user's explorer.exe running (the task needs a logged-on user)."""
    qga.sync(timeout)
    deadline = time.monotonic() + timeout
    while True:
        try:
            code, _ = qga.run(guest_script("ready.cmd"))
        except (RuntimeError, OSError):
            # The agent can stall for over 30 s while a cold boot is still busy. Reconnect and
            # resynchronise, so a late reply is not taken as the answer to the next command.
            if not qga.alive() or time.monotonic() > deadline:
                raise
            if qga.s:
                qga.s.close()
            qga.s = None
            qga.sync(max(1, deadline - time.monotonic()))
            code = -1
        if code == 0:
            return
        if time.monotonic() > deadline:
            raise RuntimeError("no desktop session in the guest (autologon?)")
        time.sleep(1)


# ---------------------------------------------------------------- helpers

def start_viewer(rd, title):
    """The bare SPICE window (viewer.py): an ordinary window without bars or grabs; the guest
    resizes with it. SPICE_NOGRAB is a second guard against a keyboard grab, which on Wayland
    would inhibit the compositor's shortcuts and send them to the guest."""
    return subprocess.Popen(
        [VIEWER, f"spice+unix://{rd}/spice.sock", title],
        env={**os.environ, "SPICE_NOGRAB": "1"}, stdout=subprocess.DEVNULL)


def wait_running(qmp, proc, timeout):
    deadline = time.monotonic() + timeout
    while True:
        if proc.poll() is not None:
            raise RuntimeError("QEMU exited")
        if qmp.cmd("query-status")["status"] == "running":
            return
        if time.monotonic() > deadline:
            raise RuntimeError("VM did not start running")
        time.sleep(0.02)


def stop(proc, qmp=None):
    if proc.poll() is None and qmp is not None:
        try:
            qmp.cmd("quit")
        except Exception:
            pass
    try:
        proc.wait(5)
    except subprocess.TimeoutExpired:
        proc.kill()
        proc.wait()


def terminate(proc):
    if proc and proc.poll() is None:
        proc.terminate()
        try:
            proc.wait(3)
        except subprocess.TimeoutExpired:
            proc.kill()


def build_iso(out, label, grafts):
    r = subprocess.run([XORRISO, "-as", "mkisofs", "-quiet", "-iso-level", "3", "-J", "-joliet-long",
                        "-R", "-V", label, "-o", str(out), "-graft-points", *grafts],
                       stdout=subprocess.DEVNULL, stderr=subprocess.PIPE)  # stderr: banner otherwise
    if r.returncode != 0:
        raise RuntimeError(f"building {out.name} failed:\n{r.stderr.decode(errors='replace')}")


def require_golden():
    if not GOLDEN.exists():
        die(f"no golden image at {GOLDEN}; run `view-pptx-setup install --iso WIN.iso` first")


# ---------------------------------------------------------------- view-pptx FILE...

def check_deck(arg):
    src = Path(arg).resolve()
    if not src.is_file():
        die(f"no such file: {arg}")
    if src.suffix.lower() not in EXTS:
        die(f"not a PowerPoint file: {src.name}")
    return src


def client(args):
    """Start one background session (a transient user service) per file and return at once."""
    usage = "usage: view-pptx [-f] FILE... | --list | --stop UNIT...|--all"
    if not args or args[0] in ("-h", "--help"):
        print(usage, file=sys.stderr)
        sys.exit(0 if args else 2)
    if args[0] == "--list":
        rows = sessions()
        for unit, desc in rows:
            print(f"{unit}\t{desc}")
        if not rows:
            print("no presentations running", file=sys.stderr)
        return
    if args[0] == "--stop":
        units = [u for u, _ in sessions()] if args[1:] == ["--all"] else args[1:]
        if not units:
            die("nothing to stop" if args[1:] == ["--all"] else usage)
        sys.exit(subprocess.run(["systemctl", "--user", "stop", *units]).returncode)
    if args[0] in ("-f", "--foreground"):
        if len(args) != 2:
            die(usage)
        session([str(check_deck(args[1]))])
        return

    decks = [check_deck(a) for a in args]
    require_golden()
    env = ["PATH", "VIEW_PPTX_GUEST", "WAYLAND_DISPLAY", "DISPLAY", "XDG_DATA_HOME", "XDG_CACHE_HOME",
           "XDG_CURRENT_DESKTOP"]
    for src in decks:
        slug = re.sub(r"[^A-Za-z0-9]+", "-", src.stem).strip("-")[:40] or "deck"
        unit = f"view-pptx-{slug}-{time.time_ns() % 10**9:09d}"
        cmd = ["systemd-run", "--user", "--quiet", "--collect", f"--unit={unit}",
               "--slice=app-view-pptx.slice", f"--description=view-pptx {src.name}",
               "--property=SyslogIdentifier=view-pptx",
               *[f"--setenv={k}={os.environ[k]}" for k in env if k in os.environ],
               sys.executable, "-I", os.path.abspath(__file__), "session", str(src)]
        r = subprocess.run(cmd)
        if r.returncode != 0:
            die(f"could not start {unit}")
        print(f"view-pptx: {src.name} -> {unit} (follow: view-pptx-log, stop: view-pptx --stop {unit})",
              file=sys.stderr)


def notify(msg):
    if shutil.which("notify-send"):
        subprocess.run(["notify-send", "-a", "view-pptx", "view-pptx", msg], check=False)


def session(args):
    """One presentation in one VM (normally a transient unit started by client()); always verbose."""
    global PREFIX
    src = check_deck(args[0])
    PREFIX = f"{src.name}: "
    require_golden()
    t0 = time.monotonic()

    def since():
        return f"{time.monotonic() - t0:.2f}s"

    CACHE.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(prefix="run-", dir=CACHE))
    rd = Path(tempfile.mkdtemp(prefix="view-pptx-", dir=RUNTIME))
    proc = viewer = qmp = None
    mode = "template" if template_valid() else "cold"
    if mode == "cold":
        log("no valid saved state (run `view-pptx-setup capture`); cold-booting, this takes longer")

    def on_signal(signum, frame):
        raise KeyboardInterrupt

    signal.signal(signal.SIGTERM, on_signal)
    signal.signal(signal.SIGHUP, on_signal)
    failed = False
    closed = threading.Event()
    reason = "slide show ended"
    try:
        # The template's disk is capture.qcow2 (over golden); a cold boot sits directly on golden.
        backing = BASE if mode == "template" else GOLDEN
        overlay = work / "overlay.qcow2"
        subprocess.run([QEMU_IMG, "create", "-q", "-f", "qcow2", "-b", str(backing), "-F", "qcow2",
                        str(overlay)], check=True)
        iso = work / "pptx.iso"
        build_iso(iso, "PPTX", [f"presentation{src.suffix.lower()}={src}"])
        log(f"overlay and CD ({src.stat().st_size / 2**20:.1f} MiB) ready after {since()}")

        def boot(mode):
            if mode == "template":
                argv = machine_args(overlay, rd, "unsafe", template_mem(TEMPLATE, shared=False))
                argv += ["-incoming", "defer"]
            else:
                argv = machine_args(overlay, rd, "unsafe")
            p = subprocess.Popen(argv, stdin=subprocess.DEVNULL)  # QEMU's stderr: this log
            q = Qmp(rd / "qmp.sock", p)
            if mode == "template":
                x_ignore_shared(q)
                q.cmd("migrate-incoming", uri=f"exec:{ZSTD} -dcq < '{DEVSTATE}'")
            wait_running(q, p, 60)
            return p, q

        try:
            proc, qmp = boot(mode)
        except RuntimeError as e:
            if proc:
                stop(proc, qmp)
            if mode == "cold":
                raise RuntimeError(f"QEMU failed to start: {e}")
            log(f"resuming failed ({e}); cold-booting instead")
            for s in ("qmp.sock", "qga.sock", "spice.sock"):
                (rd / s).unlink(missing_ok=True)
            proc = qmp = None
            mode = "cold"
            proc, qmp = boot(mode)
        log(f"VM running after {since()} ({mode}); QEMU pid {proc.pid}")

        viewer = start_viewer(rd, f"view-pptx: {src.name}")
        vm = proc

        def reaper():
            # Closing the window kills QEMU at once: the overlay is discarded anyway.
            viewer.wait()
            if vm.poll() is None:
                closed.set()
                vm.kill()

        threading.Thread(target=reaper, daemon=True).start()
        qmp.cmd("blockdev-change-medium", id="pptxcd", filename=str(iso), format="raw",
                **{"read-only-mode": "read-only"})
        qga = Qga(rd / "qga.sock", alive=lambda: vm.poll() is None)
        wait_desktop(qga, 20 if mode != "cold" else 240)
        log(f"guest desktop answering after {since()}")
        qga.cmd("guest-set-time", time=time.time_ns())  # the saved clock is stale
        code, out = qga.run(guest_script("start.cmd"))
        if code != 0:
            raise RuntimeError(f"could not start the slide show task: {out.strip()}")
        log(f"slide show requested after {since()}; memory {memory_mib(proc.pid)}")

        polls = 0
        while True:
            if proc.poll() is not None or viewer.poll() is not None:
                break
            code, out = qga.run(guest_script("poll.cmd"))
            if code != 3:
                result = out.strip()
                if result not in ("0", ""):
                    reason = f"guest reported: {result} (details in {GUEST_DIR}\\log.txt)"
                break
            polls += 1
            if polls % 120 == 0:  # about once a minute
                log(f"running {since()}; memory {memory_mib(proc.pid)}")
            time.sleep(0.5)
    except KeyboardInterrupt:
        reason = "stopped (signal)"
    except (RuntimeError, OSError, ConnectionError) as e:
        if not closed.is_set():  # errors after a window close are just the killed VM's sockets
            reason = f"failed: {e}"
            failed = True
    finally:
        if closed.is_set():
            reason = "window closed"
        mem = memory_mib(proc.pid) if proc and proc.poll() is None else ""
        # Kill rather than quit: nothing in the VM is worth keeping, and it is instant.
        if proc and proc.poll() is None:
            proc.kill()
        if proc:
            proc.wait()
        terminate(viewer)
        shutil.rmtree(work, ignore_errors=True)
        shutil.rmtree(rd, ignore_errors=True)
        log(f"{reason}; VM gone after {since()}" + (f" (memory at the end {mem})" if mem else ""))
    if failed:
        notify(f"{src.name}: {reason}")
        sys.exit(1)


# ---------------------------------------------------------------- view-pptx-setup

def invalidate_state():
    for p in (BASE, TEMPLATE, DEVSTATE, TSTAMP):
        if p.exists():
            log(f"removing {p} (the golden image is about to change)")
            p.unlink()


def require_no_sessions():
    # Running VMs sit on overlays over golden.qcow2; changing it under them corrupts them.
    rows = sessions()
    if rows:
        die("presentations are running (" + ", ".join(u for u, _ in rows) + "); "
            "close them or run `view-pptx --stop --all` first")


def make_writable():
    if GOLDEN.exists():
        GOLDEN.chmod(GOLDEN.stat().st_mode | stat.S_IWUSR)


def install(args):
    """Boot the golden image for setup: network on, Windows ISO (optional) and the tools CD."""
    win_iso = None
    if args[:1] == ["--iso"] and len(args) == 2:
        win_iso = Path(args[1]).resolve()
        if not win_iso.is_file():
            die(f"no such ISO: {args[1]}")
    elif args:
        die("usage: view-pptx-setup install [--iso WIN.iso]")
    require_no_sessions()
    DATA.mkdir(parents=True, exist_ok=True)
    (DATA / "fonts").mkdir(exist_ok=True)
    (DATA / "extra").mkdir(exist_ok=True)
    if not GOLDEN.exists():
        if not win_iso:
            die("no golden image yet: pass --iso WIN.iso")
        subprocess.run([QEMU_IMG, "create", "-q", "-f", "qcow2", str(GOLDEN), GOLDEN_SIZE], check=True)
        log(f"created {GOLDEN} ({GOLDEN_SIZE} sparse)")
    invalidate_state()
    make_writable()

    CACHE.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(prefix="setup-", dir=CACHE))
    rd = Path(tempfile.mkdtemp(prefix="view-pptx-", dir=RUNTIME))
    tools = work / "tools.iso"
    grafts = [f"/={GUEST}", f"/fonts={DATA / 'fonts'}", f"/extra={DATA / 'extra'}"]
    build_iso(tools, "VPTOOLS", grafts)
    log(f"tools CD: setup.ps1, guest tools, fonts from {DATA / 'fonts'}, extra files from {DATA / 'extra'}")

    argv = [
        QEMU, "-name", "view-pptx-setup", "-nodefaults", "-no-user-config",
        "-machine", f"{MACHINE},accel=kvm",
        "-cpu", "host,hv_relaxed,hv_vapic,hv_spinlocks=0x1fff,hv_time,hv_vpindex,hv_synic,hv_stimer",
        "-smp", str(CPUS), "-m", str(max(MEM_MIB, 4096)),  # more RAM while installing
        "-rtc", "base=localtime",
        "-device", "qxl-vga,id=video0,vgamem_mb=64",
        "-spice", f"unix=on,addr={rd}/spice.sock,disable-ticketing=on", "-display", "none",
        "-device", "virtio-serial-pci,id=vser",
        "-chardev", "spicevmc,id=vdagent,name=vdagent",
        "-device", "virtserialport,bus=vser.0,chardev=vdagent,name=com.redhat.spice.0",
        "-chardev", f"socket,id=qga,path={rd}/qga.sock,server=on,wait=off",
        "-device", "virtserialport,bus=vser.0,chardev=qga,name=org.qemu.guest_agent.0",
        "-qmp", f"unix:{rd}/qmp.sock,server=on,wait=off",
        "-device", "qemu-xhci,id=xhci", "-device", "usb-tablet,bus=xhci.0",
        "-audiodev", "pipewire,id=snd0,out.stream-name=view-pptx-setup",
        "-device", "ich9-intel-hda", "-device", "hda-output,audiodev=snd0",
        "-drive", f"if=none,id=sys,file={GOLDEN},format=qcow2,discard=unmap",
        "-device", "ide-hd,drive=sys,bus=ide.0,bootindex=1",
        "-drive", f"if=none,id=tools,media=cdrom,readonly=on,file={tools}",
        "-device", "ide-cd,drive=tools,bus=ide.2",
        # Network only during setup (Office Deployment Tool download, activation-free viewer mode).
        "-nic", "user,model=e1000e",
    ]
    if win_iso:
        argv += ["-drive", f"if=none,id=win,media=cdrom,readonly=on,file={win_iso}",
                 "-device", "ide-cd,drive=win,bus=ide.1,bootindex=0"]
    proc = subprocess.Popen(argv, stdin=subprocess.DEVNULL)
    viewer = None
    try:
        qmp = Qmp(rd / "qmp.sock", proc)
        viewer = start_viewer(rd, "view-pptx-setup")
        log("setup VM running; shut Windows down when done (closing the viewer stops the VM)")
        while proc.poll() is None and viewer.poll() is None:
            time.sleep(0.5)
        stop(proc, qmp)
    except KeyboardInterrupt:
        stop(proc, qmp)
    finally:
        terminate(viewer)
        shutil.rmtree(work, ignore_errors=True)
        shutil.rmtree(rd, ignore_errors=True)
    log("next: `view-pptx-setup capture`")


def capture(args):
    """Cold-boot the golden image with the exact run device model; save the guest RAM as the
    template and the CPU/device state separately (x-ignore-shared)."""
    require_golden()
    require_no_sessions()
    # The guest RAM lives in tmpfs during the capture: with a shared mapping of a file on disk,
    # every guest write becomes a dirty page under writeback, which stalls the booting guest.
    # It costs MEM_MIB of host RAM until the copy to disk at the end.
    shm = Path("/dev/shm") / f"view-pptx-capture-{os.getpid()}.ram"
    if shutil.disk_usage("/dev/shm").free < (MEM_MIB + 64) * 2**20:
        die(f"/dev/shm has less than {MEM_MIB + 64} MiB free")
    invalidate_state()
    # The capture never writes golden.qcow2: it ends without a guest shutdown, and after two such
    # unclean ends in a row Windows boots into Recovery. It runs on a fresh
    # capture.qcow2 over golden instead, which every presentation then uses as its base; golden
    # keeps the clean shutdown of the last `install`.
    GOLDEN.chmod(0o444)
    subprocess.run([QEMU_IMG, "create", "-q", "-f", "qcow2", "-b", str(GOLDEN), "-F", "qcow2", str(BASE)],
                   check=True)
    rd = Path(tempfile.mkdtemp(prefix="view-pptx-", dir=RUNTIME))
    tmp_dev = DEVSTATE.with_suffix(".tmp")
    tmp_ram = TEMPLATE.with_suffix(".tmp")
    proc = subprocess.Popen(machine_args(BASE, rd, "writeback", template_mem(shm, shared=True)),
                            stdin=subprocess.DEVNULL)
    viewer = qmp = None
    try:
        qmp = Qmp(rd / "qmp.sock", proc)
        viewer = start_viewer(rd, "view-pptx-setup capture")
        qga = Qga(rd / "qga.sock")
        log("waiting for the guest agent and the autologon desktop ...")
        wait_desktop(qga, 300)
        log("desktop is up. Let it settle (open PowerPoint once and close it to warm the cache),")
        input("view-pptx: then press Enter here to save the state ... ")
        x_ignore_shared(qmp)
        qmp.cmd("migrate", uri=f"exec:{ZSTD} -q -T0 -3 -c > '{tmp_dev}'")
        while True:
            st = qmp.cmd("query-migrate").get("status")
            if st == "completed":
                break
            if st in ("failed", "cancelled"):
                raise RuntimeError(f"migration {st}")
            time.sleep(0.2)
        stop(proc, qmp)
        # Sparse copy: pages the guest never touched stay holes on disk.
        subprocess.run(["cp", "--sparse=always", str(shm), str(tmp_ram)], check=True)
        shm.unlink()
        tmp_ram.rename(TEMPLATE)
        tmp_dev.rename(DEVSTATE)
        TSTAMP.write_text(stamp("MEMORY") + "\n")
        for p in (GOLDEN, BASE, TEMPLATE, DEVSTATE):
            p.chmod(0o444)
        log(f"saved {TEMPLATE.name} ({TEMPLATE.stat().st_blocks * 512 / 2**20:.0f} MiB on disk) and "
            f"{DEVSTATE.name} ({DEVSTATE.stat().st_size / 2**20:.1f} MiB); all read-only now")
    except (KeyboardInterrupt, RuntimeError, OSError, subprocess.CalledProcessError) as e:
        log(f"capture aborted: {e}" if str(e) else "capture aborted")
        for p in (tmp_dev, tmp_ram, BASE):
            p.unlink(missing_ok=True)
        stop(proc, qmp)
        sys.exit(1)
    finally:
        shm.unlink(missing_ok=True)
        terminate(viewer)
        shutil.rmtree(rd, ignore_errors=True)


def status(args):
    for p in (GOLDEN, BASE, TEMPLATE, DEVSTATE):
        if p.exists():
            st = p.stat()
            print(f"{p}: {st.st_size / 2**30:.2f} GiB apparent, {st.st_blocks * 512 / 2**30:.2f} GiB on disk, "
                  f"mode {stat.filemode(st.st_mode)}")
        else:
            print(f"{p}: missing")
    print(f"RAM template valid for this QEMU and device model: {'yes' if template_valid() else 'no'}")
    rows = sessions()
    print(f"running presentations: {len(rows)}")


def main():
    if len(sys.argv) < 2:
        die("internal: missing mode")
    mode, args = sys.argv[1], sys.argv[2:]
    if mode == "run":
        client(args)
        return
    if mode == "session":
        session(args)
        return
    sub = {"install": install, "capture": capture, "status": status}
    if not args or args[0] not in sub:
        print(__doc__.split("\n\n")[1], file=sys.stderr)
        sys.exit(2)
    sub[args[0]](args[1:])


if __name__ == "__main__":
    try:
        main()
    except RuntimeError as e:
        die(str(e))
