"""
watcher.py -- watches inbox/shopify/ and inbox/vendor/ for new files and
auto-runs the pipeline. No manual command needed once this is running.

Vendor catalogs dropped in inbox/vendor/ get moved into data/vendor_catalogs/
(where they permanently grow the color/category "brain") and archived.

Shopify exports dropped in inbox/shopify/ trigger a full pipeline run against
every vendor catalog on file, and the enriched CSV lands in output/. Two
automated follow-ups run right after, added 2026-08-05 per explicit user
request to automate as much as possible once a vendor has been run through
once:
  - image_resolver.py's resolve_images() -- auto-resolves any still-
    unresolved image combo for a vendor with a KNOWN, blindly-derivable
    image URL pattern (see VENDOR_IMAGE_PATTERNS there), writing hits into
    data/image_cache.json and a separate, distinctly-named report
    ({Vendor}_image_autoresolve_{date}.xlsx) so it's always visible what
    was automated vs. what still needs a real Claude Code session. If
    anything new was resolved, the pipeline re-runs once more to bake those
    images into the same enriched CSV.
  - price_update_report.py's build_report() -- the buyer-facing price
    report, generated automatically every time now instead of on request.

Every action (catalog added, retention pruning, Shopify export detected,
pipeline run started/finished, errors) is written to logs/watcher.log with a
timestamp, in addition to the existing console print() output -- the log
file is the permanent, reviewable record; console output is just for when
you're watching it run interactively. The log rolls over weekly (keeps 8
weeks of history) so it never grows unbounded.

When a new vendor catalog lands with no vendor_field_mappings.json entry, a
Windows desktop notification fires immediately (via plyer) alongside the log
line -- deliberately notify-only, not an attempt to auto-generate the
mapping itself: onboarding a new catalog involves real judgment calls
(matching columns to canonical fields, catching value-format quirks like
abbreviated colors, 2-dimension sizing, or a multi-brand file, setting the
right vendor display name) that this project's own onboarding workflow
treats as needing real inspection, not a blind guess -- see "New vendor
onboarding workflow" in CLAUDE.md. Note the notification can only display
while there's an active, unlocked desktop session to show it on -- if this
task is configured to run "whether user is logged on or not" and fires while
you're genuinely logged out (not just locked), the popup won't appear, but
the event is still safely recorded in logs/watcher.log either way.

Setup:
    pip install watchdog openpyxl requests plyer Pillow

Run (leave this running in a terminal, or set up as a background service --
see README.md for the launchd/systemd examples):
    python watcher.py
"""
import os, shutil, time, sys, io, logging, contextlib, threading
from datetime import datetime
from logging.handlers import TimedRotatingFileHandler
from watchdog.observers import Observer
from watchdog.events import FileSystemEventHandler

try:
    from plyer import notification as _toast
except ImportError:
    _toast = None

BASE = os.path.dirname(os.path.abspath(__file__))
INBOX_VENDOR = os.path.join(BASE, 'inbox', 'vendor')
INBOX_SHOPIFY = os.path.join(BASE, 'inbox', 'shopify')
VENDOR_CATALOG_DIR = os.path.join(BASE, 'data', 'vendor_catalogs')
ARCHIVE = os.path.join(BASE, 'archive')
LOG_DIR = os.path.join(BASE, 'logs')
LOG_PATH = os.path.join(LOG_DIR, 'watcher.log')

sys.path.insert(0, BASE)
from pipeline import run_pipeline, enforce_catalog_retention
from image_resolver import resolve_images
from price_update_report import build_report

# Daily self-restart, added 2026-08-04 per explicit user request. Python
# caches an imported module for the lifetime of the process -- `from
# pipeline import run_pipeline` above only reflects whatever pipeline.py
# looked like the moment this process started. Editing pipeline.py on disk
# afterward (a routine, frequent occurrence in this project) has NO effect
# on an already-running watcher until it's restarted; confirmed real
# incident (2026-08-04): a HOKA export was auto-processed with several days'
# worth of pipeline.py fixes silently inactive, because the watcher process
# had been running continuously since before those edits. Restarting daily
# bounds how stale it can ever get to at most ~24h, without needing any
# Windows Task Scheduler changes (which this environment can't reliably
# introspect/modify from here anyway -- `Get-ScheduledTask` and `schtasks`
# both failed to even list the task that runs this script).
#
# Implemented as a self-exec (os.execv) rather than an external
# kill-and-relaunch: it replaces the process image IN PLACE, keeping the
# same PID, so Task Scheduler's own task-instance tracking (including the
# "stop if it runs longer than 3 days" setting already confirmed disabled
# in CLAUDE.md) never sees anything happen -- no coordination with the
# scheduler needed, works identically whether started at logon, manually,
# or via `pythonw.exe` with no console.
DAILY_RESTART_HOUR = 3  # local time, low-traffic
_processing = threading.Event()  # set while a pipeline run is actively in progress


def _setup_logger():
    """Weekly-rotating file handler (rotates every Monday at midnight,
    keeps 8 weeks of backups -- ~2 months of history -- before the oldest
    file is deleted) so logs/watcher.log never grows unbounded. Console
    output is left entirely to the existing print() calls -- this logger
    only ever writes to the file."""
    os.makedirs(LOG_DIR, exist_ok=True)
    logger = logging.getLogger('watcher')
    logger.setLevel(logging.INFO)
    handler = TimedRotatingFileHandler(
        LOG_PATH, when='W0', interval=1, backupCount=8, encoding='utf-8'
    )
    handler.setFormatter(logging.Formatter(
        '%(asctime)s [%(levelname)s] %(message)s', datefmt='%Y-%m-%d %H:%M:%S'
    ))
    logger.addHandler(handler)
    return logger


log = _setup_logger()


def log_and_print(msg, level=logging.INFO):
    """Prints exactly like the original watcher did (visible when run
    manually in a terminal) AND writes the same line to logs/watcher.log
    with a timestamp (the permanent record for when nobody's watching)."""
    print(msg)
    log.log(level, msg)


def notify_user(title, message):
    """Fire-and-forget Windows desktop toast, best-effort only -- never
    raises, since a notification failing (no active desktop session, plyer
    not installed, Focus Assist, etc.) must never take down the watcher or
    stop a file from being processed. The log line this accompanies is
    always the authoritative record regardless of whether the popup
    actually rendered."""
    if _toast is None:
        log.warning("[watcher] Skipped desktop notification -- plyer not installed (pip install plyer)")
        return
    try:
        _toast.notify(title=title, message=message, app_name="JHO Shopify Watcher", timeout=15)
    except Exception as e:
        log.warning(f"[watcher] Desktop notification failed (likely no active desktop session): {e}")


class _Tee(io.TextIOBase):
    """Mirrors writes to the real stdout (so console output during a manual
    run is unchanged) while also capturing them, so pipeline.py's own
    print() statements (row counts, archived counts, output path -- none of
    which watcher.py controls directly) end up in the log too, not just a
    bare 'pipeline finished' marker.

    real_stdout can genuinely be None -- confirmed real crash (2026-07-28):
    when this script runs under pythonw.exe (no console, e.g. via Task
    Scheduler's "run whether user is logged on or not"), sys.stdout IS the
    None singleton, not just empty. The builtin print() already no-ops
    gracefully in that case; this class didn't, and crashed the whole
    pipeline run with 'NoneType has no attribute write' the moment
    pipeline.py tried to print anything -- silently losing the file (never
    archived, stuck in inbox/shopify) every time. Always still captures into
    the buffer regardless, so logging works the same whether or not there's
    a real console to mirror to."""
    def __init__(self, real_stdout):
        self.real_stdout = real_stdout
        self.buffer = io.StringIO()

    def write(self, s):
        if self.real_stdout is not None:
            self.real_stdout.write(s)
        self.buffer.write(s)
        return len(s)

    def flush(self):
        if self.real_stdout is not None:
            self.real_stdout.flush()


def wait_until_stable(path, checks=3, interval=1.0):
    """Wait until a file's size stops changing (i.e. the copy/upload finished)."""
    last_size = -1
    stable_count = 0
    while stable_count < checks:
        try:
            size = os.path.getsize(path)
        except OSError:
            time.sleep(interval)
            continue
        if size == last_size:
            stable_count += 1
        else:
            stable_count = 0
        last_size = size
        time.sleep(interval)


_handled_paths = {}  # path -> time.time() it was first claimed
_handled_paths_lock = threading.Lock()
_DEDUP_WINDOW_SECONDS = 600


class InboxHandler(FileSystemEventHandler):
    def on_created(self, event):
        if event.is_directory:
            return
        path = event.src_path
        fname = os.path.basename(path)

        # Confirmed real bug (2026-08-06): a single Copy-Item drop into
        # inbox/shopify fired on_created TWICE for products_export.csv,
        # raced on the same output filename, and crashed resolve_images()'s
        # rename step (one thread's os.replace() succeeded, the other's
        # source was already gone). An initial fix used an in-flight-only
        # guard (claim path at start, release the instant _handle()
        # returns) -- confirmed INSUFFICIENT by direct testing: a smaller
        # test drop showed the duplicate event can arrive well AFTER the
        # first call already finished (~1 minute later in one observed
        # case, a known watchdog/Windows ReadDirectoryChangesW queuing
        # quirk, not a true concurrent race every time) -- so a guard that
        # releases the moment processing finishes doesn't catch a delayed
        # duplicate. Fixed with a TIME-based debounce instead: a path stays
        # "claimed" for `_DEDUP_WINDOW_SECONDS` (10 min, comfortably longer
        # than the ~2-4 min full pipeline+image-resolve+price-report chain
        # observed so far) regardless of whether the original call has
        # already returned. A genuinely new future drop of the same
        # filename (after the window elapses, or after a watcher restart,
        # since this dict is in-memory only) is processed normally.
        with _handled_paths_lock:
            now = time.time()
            last_claimed = _handled_paths.get(path)
            if last_claimed is not None and (now - last_claimed) < _DEDUP_WINDOW_SECONDS:
                log_and_print(f"[watcher] Duplicate/delayed created-event for {fname} -- already handled "
                              f"{now - last_claimed:.0f}s ago, skipping")
                return
            _handled_paths[path] = now
        self._handle(path, fname)

    def _handle(self, path, fname):
        if path.startswith(INBOX_VENDOR) and fname.lower().endswith(('.xlsx', '.xls')):
            wait_until_stable(path)
            os.makedirs(VENDOR_CATALOG_DIR, exist_ok=True)
            dest = os.path.join(VENDOR_CATALOG_DIR, fname)
            # Confirmed real risk (2026-08-28): now that INBOX_VENDOR is
            # watched recursively (see the observer.schedule() note above),
            # files from DIFFERENT vendor subfolders can share the same
            # generic basename (e.g. two vendors both naming a file
            # 'FW 26.xlsx') -- both dest here and the archive move below
            # use the bare filename with no subfolder disambiguation, so a
            # naive copy/move would silently overwrite the FIRST vendor's
            # file with the second's, in both vendor_catalogs/ AND archive/
            # (making the original unrecoverable). If dest already exists
            # with genuinely different content, prefix the incoming file
            # with its immediate parent folder name instead of overwriting.
            # Identical content (a harmless re-save/duplicate, confirmed
            # real case with a Black Diamond file this same day) is just
            # skipped -- no need to duplicate real data.
            if os.path.exists(dest):
                import filecmp
                if filecmp.cmp(path, dest, shallow=False):
                    log_and_print(f"[watcher] {fname} is identical to the existing vendor_catalogs copy -- "
                                  f"skipping duplicate, archiving original only")
                    os.makedirs(ARCHIVE, exist_ok=True)
                    archive_dest = os.path.join(ARCHIVE, fname)
                    if os.path.exists(archive_dest):
                        os.remove(path)  # duplicate of a duplicate -- nothing new to archive either
                    else:
                        shutil.move(path, archive_dest)
                    return
                parent_name = os.path.basename(os.path.dirname(path)) or 'unknown'
                new_fname = f"{parent_name}_{fname}"
                log_and_print(f"[watcher] WARNING: {fname} collides with an existing, DIFFERENT "
                              f"vendor_catalogs file of the same name -- renaming incoming file to "
                              f"'{new_fname}' to avoid silently overwriting it")
                fname = new_fname
                dest = os.path.join(VENDOR_CATALOG_DIR, fname)
            shutil.copy2(path, dest)
            os.makedirs(ARCHIVE, exist_ok=True)
            shutil.move(path, os.path.join(ARCHIVE, fname))
            log_and_print(f"[watcher] Vendor catalog added: {fname} -- reference tables will grow on next run")
            log_and_print(f"[watcher] NOTE: {fname} needs a data/vendor_field_mappings.json entry "
                           f"(vendor/season/column mapping) before it's used correctly -- see CLAUDE.md")
            notify_user(
                "New vendor catalog needs mapping",
                f"{fname} was added but has no vendor_field_mappings.json entry yet -- "
                f"ask Claude Code to onboard it (see logs/watcher.log for the full note).",
            )
            try:
                archived = enforce_catalog_retention(max_per_vendor=3)
            except Exception:
                log.exception(f"[watcher] ERROR running catalog retention after {fname}")
                raise
            if archived:
                log_and_print(f"[watcher] Archived {len(archived)} old catalog(s) (keeping 3 most recent per vendor):")
                for vendor, old_fname in archived:
                    log_and_print(f"[watcher]   {vendor}: {old_fname} -> data/vendor_catalogs_archive/")

        elif path.startswith(INBOX_SHOPIFY) and fname.lower().endswith('.csv'):
            wait_until_stable(path)
            log_and_print(f"[watcher] New Shopify export detected: {fname} -- running pipeline...")
            start = time.time()
            tee = _Tee(sys.stdout)
            _processing.set()  # blocks the daily self-restart below until this run finishes
            try:
                with contextlib.redirect_stdout(tee):
                    out_path = run_pipeline(path)
            except Exception as e:
                log_and_print(f"[watcher] ERROR processing {fname}: {e}", level=logging.ERROR)
                log.exception(f"[watcher] Full traceback for {fname}")
            else:
                elapsed = time.time() - start
                # pipeline.py's own print() output (row counts, archived
                # count, output path) was mirrored into tee.buffer above --
                # log it now so the permanent record has the real numbers,
                # not just "it finished".
                for line in tee.buffer.getvalue().splitlines():
                    if line.strip():
                        log.info(line)
                log_and_print(f"[watcher] Pipeline finished for {fname} in {elapsed:.1f}s")

                # Auto image resolution -- added 2026-08-05 per explicit user
                # request to automate as much as possible once a vendor has
                # been run through once. Only touches vendors with a KNOWN,
                # blindly-derivable URL pattern (image_resolver.py's
                # VENDOR_IMAGE_PATTERNS) -- everything else is left flagged
                # exactly as before, still needing a real Claude Code
                # session. Writes its own distinctly-named report
                # ({Vendor}_image_autoresolve_{date}.xlsx) so it's always
                # visible what was automated vs. what still needs a session,
                # separate from the enriched CSV itself.
                try:
                    # resolve_images() also renames out_path on disk to add
                    # the '_img-checked' marker (see image_resolver.py) so
                    # the filename itself always shows whether a given
                    # enriched CSV has been through this automated pass --
                    # img_summary['enriched_path'] is the NEW name; out_path
                    # itself no longer exists on disk after this call.
                    img_summary = resolve_images(out_path)
                    out_path = img_summary['enriched_path']
                    log_and_print(
                        f"[watcher] Image auto-resolve: {img_summary['resolved']} of "
                        f"{img_summary['total_combos']} combo(s) resolved automatically "
                        f"-- {img_summary['report_path']}"
                    )
                    if img_summary['resolved'] > 0:
                        # Re-run so the just-resolved images are actually
                        # baked into the enriched CSV, not just sitting in
                        # image_cache.json unused until some future run.
                        # output_path pinned to the marked filename so this
                        # is an overwrite, not a second file.
                        log_and_print(f"[watcher] Re-running pipeline to bake in {img_summary['resolved']} newly resolved image(s)...")
                        tee2 = _Tee(sys.stdout)
                        with contextlib.redirect_stdout(tee2):
                            run_pipeline(path, output_path=out_path)
                        for line in tee2.buffer.getvalue().splitlines():
                            if line.strip():
                                log.info(line)
                except Exception:
                    log.exception(f"[watcher] ERROR during image auto-resolve for {fname}")

                # Auto price report -- added 2026-08-05 per explicit user
                # request. Runs against the same input every time a Shopify
                # export is processed, same as the enrichment pass itself.
                try:
                    price_path, price_count = build_report(path)
                    log_and_print(f"[watcher] Price report: {price_count} item(s) with a price difference -- {price_path}")
                except Exception:
                    log.exception(f"[watcher] ERROR generating price report for {fname}")

                os.makedirs(ARCHIVE, exist_ok=True)
                shutil.move(path, os.path.join(ARCHIVE, fname))
                log_and_print(f"[watcher] Archived {fname} -> archive/")
            finally:
                _processing.clear()


if __name__ == '__main__':
    for d in [INBOX_VENDOR, INBOX_SHOPIFY, VENDOR_CATALOG_DIR, ARCHIVE, LOG_DIR]:
        os.makedirs(d, exist_ok=True)

    log_and_print(f"[watcher] Starting -- watching {INBOX_VENDOR} and {INBOX_SHOPIFY}")
    log_and_print(f"[watcher] Logging to {LOG_PATH}")

    observer = Observer()
    # INBOX_VENDOR is recursive -- confirmed real bug (2026-08-28): a batch
    # vendor drop landed as per-vendor SUBFOLDERS (inbox/vendor/Helinox/,
    # /Jetty/, etc.), and recursive=False meant on_created never fired for
    # any file inside them, regardless of drop timing -- a permanent blind
    # spot, not just the usual pre-existing-file timing gap. INBOX_SHOPIFY
    # stays non-recursive since exports are always dropped flat.
    observer.schedule(InboxHandler(), INBOX_VENDOR, recursive=True)
    observer.schedule(InboxHandler(), INBOX_SHOPIFY, recursive=False)
    observer.start()
    print(f"[watcher] Watching {INBOX_VENDOR} and {INBOX_SHOPIFY} ...")
    print("[watcher] Drop files in and they'll process automatically. Ctrl+C to stop.")
    _started_date = datetime.now().date()
    try:
        while True:
            time.sleep(1)
            now = datetime.now()
            # Once per calendar day, at DAILY_RESTART_HOUR, re-exec this same
            # process so it picks up any pipeline.py/watcher.py code changes
            # made since it started -- see the comment above DAILY_RESTART_HOUR
            # for why. Skipped entirely while a pipeline run is in progress
            # (_processing) so a restart can never interrupt one mid-write;
            # it'll fire on the next idle second instead, still well within
            # the same hour in practice. _started_date guards against firing
            # twice in the same hour-3 window right after a fresh start.
            if (now.hour == DAILY_RESTART_HOUR and now.date() != _started_date
                    and not _processing.is_set()):
                log_and_print("[watcher] Daily scheduled restart (picks up any pipeline.py/watcher.py code changes on disk) ...")
                observer.stop()
                observer.join()
                os.execv(sys.executable, [sys.executable] + sys.argv)
    except KeyboardInterrupt:
        log_and_print("[watcher] Stopping (KeyboardInterrupt)")
    observer.stop()
    observer.join()
    log_and_print("[watcher] Stopped")
