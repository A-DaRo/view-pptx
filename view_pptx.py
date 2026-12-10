"""view-pptx: show presentations in PowerPoint, each in its own ephemeral Windows VM.

    view-pptx FILE...            one VM and one window per file, in the background; Esc ends it
    view-pptx -f FILE            the same in the foreground (output on the terminal)
    view-pptx --pdf [--hidden] [-o DIR|FILE.pdf] FILE...
                                 save each file as PDF with PowerPoint's own export (one hidden VM)
    view-pptx --list             running presentations
    view-pptx --stop UNIT...|--all
    view-pptx-log [ARGS]         follow the sessions' log (journalctl --user -t view-pptx)
    view-pptx-setup install [--iso WIN.iso] [--fonts fonts.zip] [--extra extra.zip] [--unattended]
                                 boot the golden image with network and the tools CD (Windows setup)
    view-pptx-setup ps [--setup] [--offline] [SCRIPT.ps1...]
                                 run PowerShell scripts in the golden image as administrator
    view-pptx-setup capture [--wait SEC]
                                 cold-boot the golden image, save template.ram + device.state.zst
    view-pptx-setup status       show the image, the saved state and whether it is valid

Images live in ~/.local/share/view-pptx (never in the Nix store). Every VM works on a
throwaway qcow2 overlay over the read-only golden image and maps the read-only RAM template
copy-on-write, so unchanged guest memory exists once on the host for all VMs. The overlay, the
CD image and the sockets are deleted when QEMU exits. Nothing runs while no presentation is open.
"""
import base64
import codecs
import hashlib
import json
import re
import os
import select
import shutil
import signal
import socket
import stat
import subprocess
import sys
import tempfile
import threading
import time
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape as xml_escape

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
CHUNK = 64 * 1024   # guest-file-read/-write size: a 1 MiB read stalled the Windows agent
PDF_TIMEOUT = 600   # seconds a deck may take to export before --pdf gives up (a dialog waits forever)
SETTLE = 60         # capture: default seconds between the PowerPoint warm-up and saving the state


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


def parse_opts(args, spec, usage):
    """Options named in spec ({option: takes a value}) and the other arguments, in order."""
    opts, rest = {}, []
    it = iter(args)
    for a in it:
        if a == "--":
            rest += list(it)
        elif a in ("-h", "--help"):
            print(usage, file=sys.stderr)
            sys.exit(0)
        elif a in spec:
            if spec[a]:
                opts[a] = next(it, None)
                if opts[a] is None:
                    die(f"{a} needs a value\n{usage}")
            else:
                opts[a] = True
        elif a.startswith("-") and a != "-":
            die(f"unknown option {a}\n{usage}")
        else:
            rest.append(a)
    return opts, rest


def ask(question):
    """Yes unless the answer starts with n; no when there is no terminal to answer on."""
    if not sys.stdin.isatty():
        return False
    try:
        return not input(f"view-pptx: {question} [Y/n] ").strip().lower().startswith("n")
    except EOFError:
        return False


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

    def send(self, execute, **arguments):
        """A command without a reply (guest-shutdown never answers)."""
        req = {"execute": execute}
        if arguments:
            req["arguments"] = arguments
        self.s.sendall(json.dumps(req).encode() + b"\n")

    def cmd(self, execute, timeout=30, **arguments):
        self.send(execute, **arguments)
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

    def run(self, argv, timeout=30, stderr=False):
        """Run a program in the guest (session 0, no desktop); return (exitcode, stdout), with its
        stderr appended if asked."""
        pid = self.cmd("guest-exec", path=argv[0], arg=argv[1:], **{"capture-output": True})["pid"]
        deadline = time.monotonic() + timeout
        while True:
            st = self.cmd("guest-exec-status", pid=pid)
            if st.get("exited"):
                streams = ("out-data", "err-data") if stderr else ("out-data",)
                out = "".join(base64.b64decode(st.get(k, "")).decode(errors="replace") for k in streams)
                return st.get("exitcode", -1), out
            if time.monotonic() > deadline:
                raise RuntimeError(f"guest command timed out: {argv}")
            time.sleep(0.1)

    def write_file(self, path, data):
        h = self.cmd("guest-file-open", path=path, mode="wb")
        try:
            for i in range(0, len(data), CHUNK):
                self.cmd("guest-file-write", handle=h,
                         **{"buf-b64": base64.b64encode(data[i:i + CHUNK]).decode()})
        finally:
            self.cmd("guest-file-close", handle=h)

    def read_file(self, path):
        """The file's bytes, or None if it cannot be opened (it does not exist yet)."""
        try:
            h = self.cmd("guest-file-open", path=path, mode="rb")
        except RuntimeError:
            return None
        parts = []
        try:
            while True:
                r = self.cmd("guest-file-read", handle=h, count=CHUNK)
                parts.append(base64.b64decode(r.get("buf-b64", "")))
                if r.get("eof") or not r.get("count"):
                    break
        finally:
            self.cmd("guest-file-close", handle=h)
        return b"".join(parts)


CMD = r"C:\Windows\System32\cmd.exe"
POWERSHELL = r"C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe"
SCHTASKS = r"C:\Windows\System32\schtasks.exe"
PDF_OUT = rf"{GUEST_DIR}\pdf-out"


def guest_script(name):
    """Helper scripts that setup.ps1 installs in C:\\view-pptx. guest-exec quotes arguments by
    MSVC rules, which cmd.exe does not follow, so the host only ever passes plain paths."""
    return [CMD, "/c", rf"{GUEST_DIR}\{name}"]


def guest_del(qga, *paths):
    for p in paths:
        qga.run([CMD, "/c", "del", "/f", "/q", p])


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


TASK_XML = """<?xml version="1.0" encoding="UTF-16"?>
<Task version="1.2" xmlns="http://schemas.microsoft.com/windows/2004/02/mit/task">
  <Principals>
    <Principal id="Author">
      <UserId>{user}</UserId>
      <LogonType>InteractiveToken</LogonType>
      <RunLevel>{level}</RunLevel>
    </Principal>
  </Principals>
  <Settings>
    <MultipleInstancesPolicy>IgnoreNew</MultipleInstancesPolicy>
    <DisallowStartIfOnBatteries>false</DisallowStartIfOnBatteries>
    <StopIfGoingOnBatteries>false</StopIfGoingOnBatteries>
    <ExecutionTimeLimit>PT0S</ExecutionTimeLimit>
  </Settings>
  <Actions Context="Author">
    <Exec>
      <Command>{command}</Command>
      <Arguments>{args}</Arguments>
    </Exec>
  </Actions>
</Task>
"""


def user_task(qga, name, ps_args, admin=False):
    """Register and start the scheduled task NAME: powershell.exe PS_ARGS on the autologon user's
    desktop (with administrator rights if admin). The agent runs as SYSTEM in session 0, where
    PowerPoint cannot be automated and no window shows; a task with the user's interactive token
    runs in their session. Registered from an XML file: schtasks then needs no password."""
    _, out = qga.run([r"C:\Windows\System32\reg.exe", "query",
                      r"HKLM\SOFTWARE\Microsoft\Windows NT\CurrentVersion\Winlogon"])
    values = dict(re.findall(r"^\s+(\S+)\s+REG_\w+\s+(.*?)\s*$", out, re.M))
    user = values.get("DefaultUserName")
    if not user:
        raise RuntimeError("no autologon account in the guest (has setup.ps1 run?)")
    if values.get("DefaultDomainName"):
        user = f"{values['DefaultDomainName']}\\{user}"
    xml = TASK_XML.format(user=xml_escape(user), level="HighestAvailable" if admin else "LeastPrivilege",
                          command=POWERSHELL, args=xml_escape(ps_args))
    path = rf"{GUEST_DIR}\{name}.xml"
    qga.write_file(path, xml.encode("utf-16"))
    try:
        for argv in (["/create", "/tn", name, "/xml", path, "/f"], ["/run", "/tn", name]):
            code, out = qga.run([SCHTASKS, *argv], stderr=True)
            if code != 0:
                raise RuntimeError(f"schtasks {argv[0]} {name}: {out.strip()}")
    finally:
        guest_del(qga, path)


def start_pdf_task(qga, job):
    """Upload pdf.ps1 with its job and start it on the user's desktop (task view-pptx-pdf)."""
    qga.run([CMD, "/c", "rmdir", "/s", "/q", PDF_OUT])  # results of an earlier run (the warm-up)
    qga.write_file(rf"{GUEST_DIR}\pdf-job.json", json.dumps(job).encode())
    qga.write_file(rf"{GUEST_DIR}\pdf.ps1", (GUEST / "pdf.ps1").read_bytes())
    user_task(qga, "view-pptx-pdf",
              rf"-NoProfile -ExecutionPolicy Bypass -WindowStyle Hidden -File {GUEST_DIR}\pdf.ps1")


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


def shutdown_guest(proc, qmp, qga=None, timeout=180):
    """Shut Windows down cleanly (the golden image must not end unclean: after two unclean ends in
    a row Windows boots into Recovery). Through the agent if there is one, else the ACPI power
    button. True once QEMU has exited by itself."""
    try:
        if qga is not None and qga.s is not None:
            qga.send("guest-shutdown", mode="powerdown")
        else:
            qmp.cmd("system_powerdown")
    except (OSError, RuntimeError):
        pass
    try:
        proc.wait(timeout)
        return True
    except subprocess.TimeoutExpired:
        log(f"Windows did not shut down within {timeout} s")
        return False


def build_iso(out, label, grafts):
    r = subprocess.run([XORRISO, "-as", "mkisofs", "-quiet", "-iso-level", "3", "-J", "-joliet-long",
                        "-R", "-V", label, "-o", str(out), "-graft-points", *grafts],
                       stdout=subprocess.DEVNULL, stderr=subprocess.PIPE)  # stderr: banner otherwise
    if r.returncode != 0:
        raise RuntimeError(f"building {out.name} failed:\n{r.stderr.decode(errors='replace')}")


def require_golden():
    if not GOLDEN.exists():
        die(f"no golden image at {GOLDEN}; run `view-pptx-setup install --iso WIN.iso` first")


def start_vm(work, rd):
    """Resume the RAM template on a throwaway overlay in work (or cold-boot when there is no valid
    saved state or resuming fails); return (QEMU process, Qmp, mode)."""
    mode = "template" if template_valid() else "cold"
    if mode == "cold":
        log("no valid saved state (run `view-pptx-setup capture`); cold-booting, this takes longer")
    # The template's disk is capture.qcow2 (over golden); a cold boot sits directly on golden.
    backing = BASE if mode == "template" else GOLDEN
    overlay = work / "overlay.qcow2"
    subprocess.run([QEMU_IMG, "create", "-q", "-f", "qcow2", "-b", str(backing), "-F", "qcow2",
                    str(overlay)], check=True)

    def boot(mode):
        if mode == "template":
            argv = machine_args(overlay, rd, "unsafe", template_mem(TEMPLATE, shared=False))
            argv += ["-incoming", "defer"]
        else:
            argv = machine_args(overlay, rd, "unsafe")
        p = subprocess.Popen(argv, stdin=subprocess.DEVNULL)  # QEMU's stderr: this log
        q = None
        try:
            q = Qmp(rd / "qmp.sock", p)
            if mode == "template":
                x_ignore_shared(q)
                q.cmd("migrate-incoming", uri=f"exec:{ZSTD} -dcq < '{DEVSTATE}'")
            wait_running(q, p, 60)
        except BaseException:
            stop(p, q)  # a QEMU left behind would hold the overlay and the sockets
            raise
        return p, q

    try:
        return (*boot(mode), mode)
    except RuntimeError as e:
        if mode == "cold":
            raise RuntimeError(f"QEMU failed to start: {e}")
        log(f"resuming failed ({e}); cold-booting instead")
        for s in ("qmp.sock", "qga.sock", "spice.sock"):
            (rd / s).unlink(missing_ok=True)
        return (*boot("cold"), "cold")


def on_signal(signum, frame):
    raise KeyboardInterrupt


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
    usage = "usage: view-pptx [-f] FILE... | --pdf [--hidden] [-o DIR|FILE.pdf] FILE... | --list | --stop UNIT...|--all"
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
    if args[0] == "--pdf":
        pdf(args[1:])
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
    signal.signal(signal.SIGTERM, on_signal)
    signal.signal(signal.SIGHUP, on_signal)
    failed = False
    closed = threading.Event()
    reason = "slide show ended"
    try:
        iso = work / "pptx.iso"
        build_iso(iso, "PPTX", [f"presentation{src.suffix.lower()}={src}"])
        log(f"CD ({src.stat().st_size / 2**20:.1f} MiB) ready after {since()}")
        proc, qmp, mode = start_vm(work, rd)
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


# ---------------------------------------------------------------- view-pptx --pdf FILE...

def password_protected(src):
    # A .pptx-style deck is a zip file; with a password it is an OLE compound file instead, and
    # PowerPoint would wait for the password. (A .ppt is always an OLE file: not checked.)
    if src.suffix.lower() in (".ppt", ".pps"):
        return False
    with open(src, "rb") as f:
        return f.read(4) == b"\xd0\xcf\x11\xe0"


def pdf_targets(decks, out):
    """Where each PDF goes: next to its deck; into directory OUT; or OUT itself for one deck and
    an OUT ending in .pdf."""
    if out is None:
        return [d.with_suffix(".pdf") for d in decks]
    if out.lower().endswith(".pdf"):
        if len(decks) != 1:
            die("-o FILE.pdf takes one deck; give a directory for several")
        return [Path(out).resolve()]
    outdir = Path(out).resolve()
    if outdir.exists() and not outdir.is_dir():
        die(f"not a directory: {out}")
    outdir.mkdir(parents=True, exist_ok=True)
    return [outdir / f"{d.stem}.pdf" for d in decks]


def pdf(args):
    """Save decks as PDF with PowerPoint's own export (File > Export: fonts embedded, links and
    bookmarks kept), all in one VM without a window. Hidden slides are left out, as PowerPoint
    does, unless --hidden. An existing PDF of the same name is replaced."""
    usage = "usage: view-pptx --pdf [--hidden] [-o DIR|FILE.pdf] FILE..."
    opts, rest = parse_opts(args, {"--hidden": False, "-o": True, "--output": True}, usage)
    if not rest:
        die(usage)
    decks = [check_deck(a) for a in rest]
    targets = pdf_targets(decks, opts.get("-o", opts.get("--output")))
    if len(set(targets)) != len(targets):
        die("two decks would get the same PDF name; export them in separate runs")
    for t in targets:
        if not os.access(t.parent, os.W_OK):
            die(f"cannot write to {t.parent}")
    require_golden()
    jobs = []
    for i, (src, dst) in enumerate(zip(decks, targets), 1):
        if password_protected(src):
            log(f"{src.name}: password-protected, skipped")
        else:
            jobs.append((i, src, dst))
    if not jobs:
        sys.exit(1)

    t0 = time.monotonic()
    CACHE.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(prefix="pdf-", dir=CACHE))
    rd = Path(tempfile.mkdtemp(prefix="view-pptx-", dir=RUNTIME))
    signal.signal(signal.SIGTERM, on_signal)
    signal.signal(signal.SIGHUP, on_signal)
    proc = None
    pending = list(jobs)
    exported = 0
    try:
        iso = work / "pptx.iso"
        names = {i: f"deck{i}{src.suffix.lower()}" for i, src, _ in jobs}
        build_iso(iso, "PPTX", [f"{names[i]}={src}" for i, src, _ in jobs])
        proc, qmp, mode = start_vm(work, rd)
        qmp.cmd("blockdev-change-medium", id="pptxcd", filename=str(iso), format="raw",
                **{"read-only-mode": "read-only"})
        qga = Qga(rd / "qga.sock", alive=lambda: proc.poll() is None)
        wait_desktop(qga, 20 if mode != "cold" else 240)
        qga.cmd("guest-set-time", time=time.time_ns())  # the dates in the PDFs
        start_pdf_task(qga, {"hidden": bool(opts.get("--hidden")),
                             "decks": [{"id": i, "name": names[i]} for i, _, _ in jobs]})
        log(f"VM ready after {time.monotonic() - t0:.1f}s ({mode}); exporting {len(jobs)} deck(s)")
        last = time.monotonic()
        while pending:
            i, src, dst = pending[0]  # the guest exports in this order
            raw = qga.read_file(rf"{PDF_OUT}\{i}.json")
            if raw is None:
                end = qga.read_file(rf"{PDF_OUT}\done")
                if end is not None:
                    raise RuntimeError(f"PowerPoint stopped: {end.decode('utf-8-sig', 'replace').strip()}")
                if proc.poll() is not None:
                    raise RuntimeError("QEMU exited")
                if time.monotonic() - last > PDF_TIMEOUT:
                    raise RuntimeError(f"{src.name}: no result after {PDF_TIMEOUT} s (a dialog in PowerPoint?)")
                time.sleep(0.3)
                continue
            pending.pop(0)
            last = time.monotonic()
            result = json.loads(raw.decode("utf-8-sig"))
            data = qga.read_file(rf"{PDF_OUT}\{i}.pdf") if result.get("ok") else None
            if not data or not data.startswith(b"%PDF"):
                log(f"{src.name}: export failed: {result.get('error') or 'no PDF written'}")
                continue
            part = dst.with_name(f".{dst.name}.part")
            try:
                part.write_bytes(data)
                os.replace(part, dst)
            finally:
                part.unlink(missing_ok=True)
            exported += 1
            log(f"{src.name} -> {dst} ({result.get('pages')} pages, {len(data) / 2**20:.1f} MiB, "
                f"{result.get('ms', 0) / 1000:.1f}s)")
    except KeyboardInterrupt:
        log("stopped (signal)")
    except (RuntimeError, OSError, ConnectionError, ValueError) as e:
        log(f"failed: {e}")
    finally:
        if proc and proc.poll() is None:
            proc.kill()
        if proc:
            proc.wait()
        shutil.rmtree(work, ignore_errors=True)
        shutil.rmtree(rd, ignore_errors=True)
    log(f"{exported} of {len(decks)} exported in {time.monotonic() - t0:.1f}s")
    if exported < len(decks):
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


def unpack(archive, sub):
    """Extract fonts.zip or extra.zip into DATA/<sub> (no unzip needed). A top folder named <sub>
    in the archive, as in the bundled zips, is optional."""
    dest = (DATA / sub).resolve()
    with zipfile.ZipFile(archive) as z:
        files = [m for m in z.infolist() if not m.is_dir()]
        strip = all(m.filename.startswith(f"{sub}/") for m in files)
        for m in files:
            target = (dest / (m.filename[len(sub) + 1:] if strip else m.filename)).resolve()
            if not target.is_relative_to(dest):
                die(f"{archive}: refusing {m.filename} (outside {dest})")
            target.parent.mkdir(parents=True, exist_ok=True)
            with z.open(m) as f, open(target, "wb") as out:
                shutil.copyfileobj(f, out)
    log(f"unpacked {len(files)} files from {Path(archive).name} into {dest}")


def tools_cd(work):
    """The VPTOOLS CD: setup.ps1, setup.cmd and the other guest scripts, the guest tools, and the
    fonts and extra files from DATA."""
    (DATA / "fonts").mkdir(parents=True, exist_ok=True)
    (DATA / "extra").mkdir(exist_ok=True)
    tools = work / "tools.iso"
    build_iso(tools, "VPTOOLS", [f"/={GUEST}", f"/fonts={DATA / 'fonts'}", f"/extra={DATA / 'extra'}"])
    log(f"tools CD: setup.ps1, guest tools, fonts from {DATA / 'fonts'}, extra files from {DATA / 'extra'}")
    return tools


def setup_args(rd, tools, title, win_iso=None, unattend=None, net=True):
    """The setup VM (install, ps): the golden image itself, the tools CD, network unless net is
    False, optionally the Windows ISO to boot from and a USB stick with an answer file."""
    argv = [
        QEMU, "-name", title, "-nodefaults", "-no-user-config",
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
        "-audiodev", f"pipewire,id=snd0,out.stream-name={title}",
        "-device", "ich9-intel-hda", "-device", "hda-output,audiodev=snd0",
        "-drive", f"if=none,id=sys,file={GOLDEN},format=qcow2,discard=unmap",
        "-device", "ide-hd,drive=sys,bus=ide.0,bootindex=1",
        "-drive", f"if=none,id=tools,media=cdrom,readonly=on,file={tools}",
        "-device", "ide-cd,drive=tools,bus=ide.2",
        # Network only during setup (Office Deployment Tool download, activation-free viewer mode).
        "-nic", "user,model=e1000e" if net else "none",
    ]
    if win_iso:
        argv += ["-drive", f"if=none,id=win,media=cdrom,readonly=on,file={win_iso}",
                 "-device", "ide-cd,drive=win,bus=ide.1,bootindex=0"]
    if unattend:
        # QEMU's virtual FAT drive over a directory holding Autounattend.xml, as a USB stick:
        # Windows Setup reads removable read/write media before CDs, so this answer file wins
        # over the Tiny10 ISO's own.
        argv += ["-drive", f"if=none,id=unattend,format=raw,file=fat:{unattend},readonly=on",
                 "-device", "usb-storage,bus=xhci.0,drive=unattend,removable=on"]
    return argv


def install(args):
    """Boot the golden image for setup: network on, Windows ISO (optional) and the tools CD. When
    Windows shuts itself down, offer to capture (--unattended: capture without asking)."""
    usage = "usage: view-pptx-setup install [--iso WIN.iso] [--fonts fonts.zip] [--extra extra.zip] [--unattended]"
    opts, rest = parse_opts(args, {"--iso": True, "--fonts": True, "--extra": True, "--unattended": False},
                            usage)
    if rest:
        die(usage)
    win_iso = None
    if "--iso" in opts:
        win_iso = Path(opts["--iso"]).resolve()
        if not win_iso.is_file():
            die(f"no such ISO: {opts['--iso']}")
    unattended = opts.get("--unattended", False)
    if unattended and not win_iso:
        die("--unattended installs Windows: it needs --iso WIN.iso")
    if unattended and GOLDEN.exists():
        die(f"--unattended installs onto a new, empty disk, but {GOLDEN} exists; remove it to start "
            "over, or run install without --unattended to change the installed Windows")
    zips = [(Path(opts[f"--{sub}"]), sub) for sub in ("fonts", "extra") if f"--{sub}" in opts]
    for z, _ in zips:
        if not z.is_file() or not zipfile.is_zipfile(z):
            die(f"no such zip file: {z}")
    require_no_sessions()
    DATA.mkdir(parents=True, exist_ok=True)
    for z, sub in zips:
        unpack(z, sub)
    fresh = not GOLDEN.exists()
    if fresh:
        if not win_iso:
            die("no golden image yet: pass --iso WIN.iso")
        subprocess.run([QEMU_IMG, "create", "-q", "-f", "qcow2", str(GOLDEN), GOLDEN_SIZE], check=True)
        log(f"created {GOLDEN} ({GOLDEN_SIZE} sparse)")
    invalidate_state()
    make_writable()

    CACHE.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(prefix="setup-", dir=CACHE))
    rd = Path(tempfile.mkdtemp(prefix="view-pptx-", dir=RUNTIME))
    unattend = None
    if unattended:
        unattend = work / "unattend"
        unattend.mkdir()
        shutil.copy(GUEST / "unattend.xml", unattend / "Autounattend.xml")
    proc = subprocess.Popen(setup_args(rd, tools_cd(work), "view-pptx-setup", win_iso, unattend),
                            stdin=subprocess.DEVNULL)
    viewer = qmp = None
    shut_down = False
    try:
        qmp = Qmp(rd / "qmp.sock", proc)
        viewer = start_viewer(rd, "view-pptx-setup")
        if unattended:
            log("unattended install (beta): Windows installs itself (local account 'user' without a "
                "password), runs setup.ps1 and shuts down, then the snapshot is captured. This takes "
                "20-60 minutes; closing the window stops it")
        elif fresh:
            log("setup VM running. Install Windows with a local account without a password, then "
                "double-click setup.cmd on the VPTOOLS CD; it shuts Windows down at the end "
                "(closing the window stops the VM)")
        else:
            log("setup VM running. Change what you need (setup.cmd on the VPTOOLS CD sets "
                "everything up again), then shut Windows down (closing the window stops the VM)")
        while proc.poll() is None and viewer.poll() is None:
            time.sleep(0.5)
        shut_down = proc.poll() == 0  # Windows went off by itself, not: the window was closed
    except KeyboardInterrupt:
        pass
    finally:
        stop(proc, qmp)
        terminate(viewer)
        shutil.rmtree(work, ignore_errors=True)
        shutil.rmtree(rd, ignore_errors=True)
    if not shut_down:
        log("VM stopped; next: `view-pptx-setup install` to go on, then `view-pptx-setup capture`")
        return
    log("Windows has shut down")
    if unattended or ask("Capture the snapshot now?"):
        capture([])
    else:
        log("next: `view-pptx-setup capture`")


RERUN_SETUP = b"""# view-pptx-setup ps --setup: setup.ps1 once more, from the tools CD in this VM.
$cd = [IO.DriveInfo]::GetDrives() | Where-Object { $_.IsReady -and $_.VolumeLabel -eq 'VPTOOLS' } |
    Select-Object -First 1
if (-not $cd) { throw 'the VPTOOLS CD is not in a drive' }
& (Join-Path $cd.RootDirectory 'setup.ps1') -Quiet
exit 0
"""


def run_script(qga, data):
    """Run one PowerShell script through ps-run.ps1 (the task view-pptx-ps: the user's desktop,
    administrator rights); show its output as it comes; return its exit code."""
    if not data.startswith(codecs.BOM_UTF8):
        try:
            data.decode("utf-8")
            data = codecs.BOM_UTF8 + data  # Windows PowerShell reads a script without one as ANSI
        except UnicodeDecodeError:
            pass
    guest_del(qga, rf"{GUEST_DIR}\ps-log.txt", rf"{GUEST_DIR}\ps-done")
    qga.write_file(rf"{GUEST_DIR}\ps-script.ps1", data)
    qga.write_file(rf"{GUEST_DIR}\ps-run.ps1", (GUEST / "ps-run.ps1").read_bytes())
    user_task(qga, "view-pptx-ps", rf"-NoProfile -ExecutionPolicy Bypass -File {GUEST_DIR}\ps-run.ps1",
              admin=True)
    shown = 0
    while True:
        done = qga.read_file(rf"{GUEST_DIR}\ps-done")  # before the log: then the log is complete
        out = qga.read_file(rf"{GUEST_DIR}\ps-log.txt") or b""
        end = len(out) if done is not None else out.rfind(b"\n", shown) + 1  # whole lines only
        if end > shown:
            sys.stdout.write(out[shown:end].decode("utf-8", "replace").replace("\r\n", "\n"))
            sys.stdout.flush()
            shown = end
        if done is not None:
            try:
                return int(done.strip() or b"1")
            except ValueError:
                return 1
        if not qga.alive():
            raise RuntimeError("QEMU exited")
        time.sleep(0.5)


def ps(args):
    """Run PowerShell scripts in the golden image, one after the other, on the autologon user's
    desktop with administrator rights (network on unless --offline), then shut Windows down and
    offer to capture. --setup first runs setup.ps1 again from the tools CD (new fonts or extra
    files, a newer setup.ps1), without any clicking."""
    usage = "usage: view-pptx-setup ps [--setup] [--offline] [SCRIPT.ps1...]"
    opts, rest = parse_opts(args, {"--setup": False, "--offline": False}, usage)
    scripts = [Path(a).resolve() for a in rest]
    for s in scripts:
        if not s.is_file():
            die(f"no such script: {s}")
    jobs = [("setup.ps1 (tools CD)", RERUN_SETUP)] if opts.get("--setup") else []
    jobs += [(s.name, s.read_bytes()) for s in scripts]
    if not jobs:
        die(usage)
    require_golden()
    require_no_sessions()
    invalidate_state()
    make_writable()

    CACHE.mkdir(parents=True, exist_ok=True)
    work = Path(tempfile.mkdtemp(prefix="setup-", dir=CACHE))
    rd = Path(tempfile.mkdtemp(prefix="view-pptx-", dir=RUNTIME))
    proc = subprocess.Popen(setup_args(rd, tools_cd(work), "view-pptx-setup", net=not opts.get("--offline")),
                            stdin=subprocess.DEVNULL)
    viewer = qmp = qga = None
    ok = shut_down = False
    try:
        qmp = Qmp(rd / "qmp.sock", proc)
        viewer = start_viewer(rd, "view-pptx-setup ps")
        qga = Qga(rd / "qga.sock", alive=lambda: proc.poll() is None)
        log("waiting for the guest agent and the autologon desktop ...")
        wait_desktop(qga, 300)
        for name, data in jobs:
            log(f"running {name} ...")
            code = run_script(qga, data)
            log(f"{name}: exit code {code}")
            if code != 0:
                break
        else:
            ok = True
        qga.run([SCHTASKS, "/delete", "/tn", "view-pptx-ps", "/f"])
        guest_del(qga, rf"{GUEST_DIR}\ps-run.ps1", rf"{GUEST_DIR}\ps-log.txt", rf"{GUEST_DIR}\ps-done")
        log("shutting Windows down ...")
        shut_down = shutdown_guest(proc, qmp, qga)
    except KeyboardInterrupt:
        if qmp is not None:
            log("interrupted; shutting Windows down")
            shut_down = shutdown_guest(proc, qmp, timeout=60)
    except (RuntimeError, OSError, ConnectionError) as e:
        log(f"failed: {e}; shutting Windows down")
        if proc.poll() is None and qmp is not None:
            shut_down = shutdown_guest(proc, qmp, timeout=120)
    finally:
        stop(proc, qmp)
        terminate(viewer)
        shutil.rmtree(work, ignore_errors=True)
        shutil.rmtree(rd, ignore_errors=True)
    if not (ok and shut_down):
        die("not all scripts ran through" if shut_down else "Windows did not shut down cleanly")
    if ask("Capture the snapshot now?"):
        capture([])
    else:
        log("next: `view-pptx-setup capture`")


def warm_up(qga):
    """Run PowerPoint once through pdf.ps1 (a blank deck exported to PDF), so the snapshot holds a
    PowerPoint, and a PowerShell, that have run before: both start faster in every session and
    export. Replaces opening PowerPoint by hand before a capture. A failure only costs speed."""
    log("warming up PowerPoint ...")
    try:
        start_pdf_task(qga, {"hidden": False, "decks": [], "warmup": True})
        deadline = time.monotonic() + 180
        while (end := qga.read_file(rf"{PDF_OUT}\done")) is None:
            if time.monotonic() > deadline:
                raise RuntimeError("no result after 180 s")
            time.sleep(0.5)
        msg = end.decode("utf-8-sig", "replace").strip()
        log(f"warm-up: {msg}" if msg else "PowerPoint has run once")
    except (RuntimeError, OSError) as e:
        log(f"warm-up failed ({e}); going on")
        qga.run([r"C:\Windows\System32\taskkill.exe", "/f", "/im", "POWERPNT.EXE"])
    qga.run([CMD, "/c", "rmdir", "/s", "/q", PDF_OUT])
    guest_del(qga, rf"{GUEST_DIR}\pdf.ps1", rf"{GUEST_DIR}\pdf-job.json")


def settle(seconds):
    """Wait so the guest's work after logon is done before saving; Enter ends the wait early."""
    if seconds <= 0:
        return
    tty = sys.stdin.isatty()
    log(f"saving the state in {seconds} s" + ("; press Enter to save now" if tty else ""))
    deadline = time.monotonic() + seconds
    while (left := deadline - time.monotonic()) > 0:
        if not tty:
            time.sleep(left)
        elif select.select([sys.stdin], [], [], left)[0]:
            sys.stdin.readline()
            return


def capture(args):
    """Cold-boot the golden image with the exact run device model; save the guest RAM as the
    template and the CPU/device state separately (x-ignore-shared)."""
    usage = "usage: view-pptx-setup capture [--wait SEC]"
    opts, rest = parse_opts(args, {"--wait": True}, usage)
    if rest or not str(opts.get("--wait", SETTLE)).isdigit():
        die(usage)
    wait = int(opts.get("--wait", SETTLE))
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
        qga = Qga(rd / "qga.sock", alive=lambda: proc.poll() is None)
        log("waiting for the guest agent and the autologon desktop ...")
        wait_desktop(qga, 300)
        log("desktop is up")
        warm_up(qga)
        settle(wait)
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
    for sub in ("fonts", "extra"):
        d = DATA / sub
        n = sum(1 for p in d.rglob("*") if p.is_file()) if d.is_dir() else 0
        print(f"{d}: {n} files for the tools CD")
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
    sub = {"install": install, "ps": ps, "capture": capture, "status": status}
    if not args or args[0] not in sub:
        print(__doc__.split("\n\n")[1], file=sys.stderr)
        sys.exit(2)
    sub[args[0]](args[1:])


if __name__ == "__main__":
    try:
        main()
    except RuntimeError as e:
        die(str(e))
