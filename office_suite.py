"""
Okul Revir Defteri — Çevrimdışı Office Stüdyosu, Sürüm Geçmişi ve Yerel Microsoft Office Canlı Köprüsü (office_suite.py)

Özellikler:
- Otomatik Sürüm Geçmişi (`revir_evraklari/.versions/`): Dosya başına son 5 sürüm koruması ve tek tıkla geri yükleme
- Güvenli Yerel Microsoft Office / Sistem Uygulaması Köprüsü (`open_evrak_in_system_app`) + Path Traversal Koruması
- Canlı Dosya Değişiklik İzleyicisi (`mtime` + boyut/SHA-256 + `~$` Office kilit takibi ve otomatik kapak yenileme)
- Ortak Tam Ekran Office Stüdyo Çerçevesi ve Klavye Kısayol Yöneticisi (`Ctrl+S`, `Ctrl+Z`, `Ctrl+Y`, `Ctrl+F`)
"""
from __future__ import annotations

import hashlib
import html
import json
import os
import shutil
import subprocess
import sys
import threading
import time
from datetime import datetime
from pathlib import Path
from typing import Any, Callable


# ==============================================================================
# 1. DEPO GÜVENLİĞİ, GEÇİCİ KİLİT DOSYASI FİLTRESİ VE YOL DOĞRULAMA
# ==============================================================================

_IGNORED_EXACT_NAMES = frozenset({"thumbs.db", "desktop.ini", ".ds_store"})


def is_ignored_depot_filename(name: str) -> bool:
	"""Gizli dosyaları (`.`), Microsoft Office geçici kilit dosyalarını (`~$`) ve işletim sistemi kalıntılarını filtreler."""
	nm = str(name or "").strip()
	if not nm:
		return True
	if nm.startswith(".") or nm.startswith("~$") or nm.startswith(".~lock."):
		return True
	if nm.lower() in _IGNORED_EXACT_NAMES:
		return True
	if nm.lower().endswith(".tmp"):
		return True
	return False


def has_office_lock_file(file_path: Path) -> bool:
	"""Belirtilen Office belgesi için aynı klasörde aktif bir `~$` veya LibreOffice `.~lock.` kilidi olup olmadığını denetler."""
	try:
		parent = file_path.parent
		nm = file_path.name
		# Word bazen ilk 2 karakteri ~$ ile değiştirir (uzun dosya adlarında) veya doğrudan başına ~$ ekler
		candidates = [
			parent / f"~${nm}",
			parent / f".~lock.{nm}#",
		]
		if len(nm) > 2:
			candidates.append(parent / f"~${nm[2:]}")
		return any(c.exists() for c in candidates)
	except Exception:
		return False


def resolve_safe_evrak_path(evrak_dir: Path, filename: str, *, must_exist: bool = True) -> Path:
	"""
	Yalnızca `evrak_dir` kök dizini altındaki geçerli evrak dosyalarına izin verir.
	Path traversal (`../`, mutlak yol, alt dizin kaçışı, gizli dosya ve `~$` kilit dosyaları) girişimlerini reddeder.
	"""
	raw_name = str(filename or "").strip()
	if not raw_name:
		raise ValueError("Dosya adı boş olamaz.")
	if "/" in raw_name or "\\" in raw_name or ".." in raw_name or ":" in raw_name:
		raise ValueError("Geçersiz dosya adı veya dizin geçiş girişimi engellendi.")
	if is_ignored_depot_filename(raw_name):
		raise ValueError("Gizli veya geçici kilit dosyaları açılamaz.")

	root_resolved = Path(evrak_dir).resolve()
	target_resolved = (root_resolved / raw_name).resolve()
	try:
		rel = target_resolved.relative_to(root_resolved)
	except ValueError as exc:
		raise ValueError("Dosya yolu Evrak Deposu dışına çıkamaz.") from exc

	if len(rel.parts) != 1:
		raise ValueError("Alt dizin erişimine izin verilmiyor.")
	if must_exist and (not target_resolved.exists() or not target_resolved.is_file()):
		raise FileNotFoundError(f"Evrak deposunda dosya bulunamadı: {raw_name}")
	return target_resolved


def _compute_file_sha256(file_path: Path) -> str:
	h = hashlib.sha256()
	with open(file_path, "rb") as f:
		while True:
			chunk = f.read(65536)
			if not chunk:
				break
			h.update(chunk)
	return h.hexdigest()


def format_bytes_tr(num_bytes: int) -> str:
	val = float(max(0, int(num_bytes or 0)))
	for unit in ("B", "KB", "MB", "GB"):
		if val < 1024.0 or unit == "GB":
			return f"{int(val)} {unit}" if unit == "B" else f"{val:.1f} {unit}"
		val /= 1024.0
	return f"{val:.1f} GB"


# ==============================================================================
# 2. OTOMATİK SÜRÜM GEÇMİŞİ YÖNETİCİSİ (`revir_evraklari/.versions/`)
# ==============================================================================

_VERSION_REASON_LABELS = {
	"save": "Stüdyo Kaydı Öncesi",
	"office_open": "Office Açılışı Öncesi",
	"office_sync": "Office Kaydı Öncesi",
	"before_restore": "Geri Yükleme Öncesi",
	"convert": "Format Dönüştürme Öncesi",
	"page_ops": "Sayfa İşlemi Öncesi",
	"auto": "Otomatik Yedek",
}

MAX_VERSIONS_PER_DOCUMENT = 5


def _version_bucket_dir(file_path: Path, evrak_dir: Path | None = None) -> Path:
	base_dir = Path(evrak_dir).resolve() if evrak_dir is not None else file_path.resolve().parent
	name_key = hashlib.sha256(file_path.name.encode("utf-8")).hexdigest()[:16]
	return base_dir / ".versions" / name_key


def _load_version_manifest(bucket_dir: Path) -> list[dict[str, Any]]:
	manifest_p = bucket_dir / "manifest.json"
	if not manifest_p.exists():
		return []
	try:
		raw = json.loads(manifest_p.read_text(encoding="utf-8"))
		if isinstance(raw, dict) and isinstance(raw.get("versions"), list):
			return [x for x in raw["versions"] if isinstance(x, dict)]
		if isinstance(raw, list):
			return [x for x in raw if isinstance(x, dict)]
	except Exception:
		pass
	return []


def _save_version_manifest(bucket_dir: Path, original_name: str, versions: list[dict[str, Any]]) -> None:
	bucket_dir.mkdir(parents=True, exist_ok=True)
	payload = {
		"original_name": original_name,
		"updated_at": datetime.now().isoformat(timespec="seconds"),
		"versions": versions,
	}
	tmp_p = bucket_dir / "manifest.json.tmp"
	tmp_p.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
	tmp_p.replace(bucket_dir / "manifest.json")


def create_document_version_backup(
	file_path: Path,
	evrak_dir: Path | None = None,
	*,
	reason: str = "save",
	max_versions: int = MAX_VERSIONS_PER_DOCUMENT,
	raw_bytes_override: bytes | None = None,
) -> Path | None:
	"""
	Bir evrak üzerine yazılmadan veya yerel Office'te açılmadan hemen önce zaman damgalı yedek alır.
	Dosya başına en fazla `max_versions` (varsayılan 5) sürüm tutar; aynı içerik (SHA-256) art arda yedeklenirse
	gereksiz kopya üretmez.
	"""
	if raw_bytes_override is None and (not file_path.exists() or not file_path.is_file()):
		return None
	try:
		data = raw_bytes_override if raw_bytes_override is not None else file_path.read_bytes()
	except Exception:
		return None
	if not data:
		return None

	sha = hashlib.sha256(data).hexdigest()
	bucket = _version_bucket_dir(file_path, evrak_dir)
	bucket.mkdir(parents=True, exist_ok=True)
	entries = _load_version_manifest(bucket)

	# Geçersiz / silinmiş yedek kayıtlarını temizle
	valid_entries: list[dict[str, Any]] = []
	for item in entries:
		bf = str(item.get("backup_filename") or "")
		if bf and (bucket / bf).exists():
			valid_entries.append(item)
	entries = valid_entries

	# En son yedek ile birebir aynı içerikse yeni slot harcama
	if entries and entries[0].get("sha256") == sha:
		latest_p = bucket / str(entries[0]["backup_filename"])
		if latest_p.exists():
			return latest_p

	now = datetime.now()
	stamp = now.strftime("%Y%m%d_%H%M%S_%f")[:19]
	ver_id = f"v_{stamp}_{sha[:6]}"
	ext = file_path.suffix.lower() or ".bin"
	backup_fn = f"{ver_id}{ext}"
	backup_path = bucket / backup_fn
	backup_path.write_bytes(data)

	new_entry = {
		"version_id": ver_id,
		"original_name": file_path.name,
		"backup_filename": backup_fn,
		"created_at": now.isoformat(timespec="seconds"),
		"size": len(data),
		"sha256": sha,
		"reason": reason if reason in _VERSION_REASON_LABELS else "auto",
	}
	entries.insert(0, new_entry)

	limit = max(1, int(max_versions or MAX_VERSIONS_PER_DOCUMENT))
	while len(entries) > limit:
		removed = entries.pop()
		old_fn = str(removed.get("backup_filename") or "")
		if old_fn:
			try:
				(bucket / old_fn).unlink(missing_ok=True)
			except Exception:
				pass

	_save_version_manifest(bucket, file_path.name, entries)
	return backup_path


def list_document_versions(file_path: Path, evrak_dir: Path | None = None) -> list[dict[str, Any]]:
	"""Belgeye ait kayıtlı sürümleri en yeniden en eskiye doğru listeler."""
	bucket = _version_bucket_dir(file_path, evrak_dir)
	if not bucket.exists():
		return []
	entries = _load_version_manifest(bucket)
	out: list[dict[str, Any]] = []
	for idx, item in enumerate(entries):
		bf = str(item.get("backup_filename") or "")
		bp = bucket / bf
		if not bf or not bp.exists():
			continue
		iso_s = str(item.get("created_at") or "")
		try:
			dt_lbl = datetime.fromisoformat(iso_s).strftime("%d.%m.%Y %H:%M:%S")
		except Exception:
			dt_lbl = iso_s or "—"
		rsn = str(item.get("reason") or "auto")
		sz = int(item.get("size") or bp.stat().st_size)
		out.append({
			"index": idx + 1,
			"version_id": str(item.get("version_id") or bf),
			"created_at": iso_s,
			"created_label": dt_lbl,
			"size": sz,
			"size_label": format_bytes_tr(sz),
			"sha256": str(item.get("sha256") or ""),
			"reason": rsn,
			"reason_label": _VERSION_REASON_LABELS.get(rsn, "Otomatik Yedek"),
			"backup_path": bp,
		})
	return out


def restore_document_version(
	file_path: Path,
	version_id: str,
	evrak_dir: Path | None = None,
	*,
	max_versions: int = MAX_VERSIONS_PER_DOCUMENT,
) -> tuple[bool, str]:
	"""Seçilen sürümü geri yükler; geri yüklemeden önce mevcut dosyayı da otomatik yedekler."""
	versions = list_document_versions(file_path, evrak_dir)
	target_v = next((v for v in versions if v["version_id"] == str(version_id)), None)
	if target_v is None:
		return False, "Seçilen sürüm yedeği bulunamadı."

	bp: Path = target_v["backup_path"]
	if not bp.exists():
		return False, "Yedek dosyası diskte bulunamadı."

	try:
		restore_bytes = bp.read_bytes()
		if file_path.exists():
			cur_sha = _compute_file_sha256(file_path)
			if cur_sha != target_v.get("sha256"):
				create_document_version_backup(
					file_path,
					evrak_dir,
					reason="before_restore",
					max_versions=max_versions,
				)
		tmp_target = file_path.parent / f".restore_{os.getpid()}_{file_path.name}.tmp"
		tmp_target.write_bytes(restore_bytes)
		tmp_target.replace(file_path)
		return True, f"⏪ `{file_path.name}` belgesi **{target_v['created_label']}** tarihli sürüme geri yüklendi."
	except Exception as exc:
		return False, f"Sürüm geri yükleme hatası: {exc}"


def cleanup_document_versions(file_path: Path, evrak_dir: Path | None = None) -> None:
	"""Evrak silindiğinde sürüm geçmişi klasörünü de temizler."""
	bucket = _version_bucket_dir(file_path, evrak_dir)
	if bucket.exists():
		shutil.rmtree(bucket, ignore_errors=True)


def rename_document_versions(old_path: Path, new_path: Path, evrak_dir: Path | None = None) -> None:
	"""Evrak yeniden adlandırıldığında sürüm geçmişini yeni dosya adına taşır."""
	old_bucket = _version_bucket_dir(old_path, evrak_dir)
	if not old_bucket.exists():
		return
	new_bucket = _version_bucket_dir(new_path, evrak_dir)
	if new_bucket.exists():
		shutil.rmtree(new_bucket, ignore_errors=True)
	try:
		new_bucket.parent.mkdir(parents=True, exist_ok=True)
		old_bucket.rename(new_bucket)
		entries = _load_version_manifest(new_bucket)
		for e in entries:
			e["original_name"] = new_path.name
		_save_version_manifest(new_bucket, new_path.name, entries)
	except Exception:
		pass


# ==============================================================================
# 3. YEREL MICROSOFT OFFICE BAŞLATICI VE CANLI SENKRONİZASYON İZLEYİCİSİ
# ==============================================================================

class OfficeLiveSyncManager:
	"""
	Masaüstünde (Word, Excel, PowerPoint, Acrobat vb.) açılan evrakların diskteki değişikliklerini
	(`mtime_ns`, dosya boyutu, SHA-256 ve `~$` kilit durumu) arka planda izler.
	Kullanıcı gerçek Office uygulamasında `Ctrl+S` yaptığında:
	  1) Önceki bellek kopyasını `.versions/` altına otomatik yedekler,
	  2) `.thumbnails/` kapak önizlemesini anında yeniler,
	  3) Arayüze (`pywebview` JS kancası veya durum sorgusu üzerinden) canlı bildirim gönderir.
	"""

	def __init__(self) -> None:
		self._lock = threading.RLock()
		self._watched: dict[str, dict[str, Any]] = {}
		self._stop_event = threading.Event()
		self._thread: threading.Thread | None = None
		self._window_holder: dict[str, Any] | None = None
		self._cover_callback: Callable[[Path], Any] | None = None

	def attach_desktop_context(
		self,
		window_holder: dict[str, Any] | None = None,
		cover_callback: Callable[[Path], Any] | None = None,
	) -> None:
		with self._lock:
			if window_holder is not None:
				self._window_holder = window_holder
			if cover_callback is not None:
				self._cover_callback = cover_callback

	def watch_file(
		self,
		file_path: Path,
		evrak_dir: Path | None = None,
		cover_callback: Callable[[Path], Any] | None = None,
	) -> dict[str, Any]:
		resolved = file_path.resolve()
		ed_resolved = Path(evrak_dir).resolve() if evrak_dir is not None else resolved.parent
		stat = resolved.stat()
		raw_bytes = resolved.read_bytes()
		sha = hashlib.sha256(raw_bytes).hexdigest()
		now_iso = datetime.now().isoformat(timespec="seconds")

		with self._lock:
			if cover_callback is not None:
				self._cover_callback = cover_callback
			existing = self._watched.get(str(resolved))
			sync_count = int(existing.get("sync_count", 0)) if existing else 0
			entry = {
				"path": resolved,
				"evrak_dir": ed_resolved,
				"filename": resolved.name,
				"mtime_ns": stat.st_mtime_ns,
				"size": stat.st_size,
				"sha256": sha,
				"last_snapshot_bytes": raw_bytes if len(raw_bytes) <= 25 * 1024 * 1024 else None,
				"opened_at": now_iso,
				"last_synced_at": existing.get("last_synced_at", "") if existing else "",
				"sync_count": sync_count,
				"is_locked": has_office_lock_file(resolved),
			}
			self._watched[str(resolved)] = entry
			self._ensure_worker_locked()
			return self._public_status(entry)

	def _ensure_worker_locked(self) -> None:
		if self._thread is not None and self._thread.is_alive():
			return
		self._stop_event.clear()
		self._thread = threading.Thread(
			target=self._poll_loop,
			daemon=True,
			name="RevirOfficeLiveSyncWatcher",
		)
		self._thread.start()

	def stop(self) -> None:
		self._stop_event.set()
		th = self._thread
		if th is not None and th.is_alive() and th is not threading.current_thread():
			th.join(timeout=1.5)
		with self._lock:
			self._watched.clear()
			self._thread = None

	@staticmethod
	def _public_status(entry: dict[str, Any]) -> dict[str, Any]:
		ls = str(entry.get("last_synced_at") or "")
		ls_lbl = ""
		if ls:
			try:
				ls_lbl = datetime.fromisoformat(ls).strftime("%H:%M:%S")
			except Exception:
				ls_lbl = ls
		return {
			"watching": True,
			"filename": entry["filename"],
			"mtime_ns": entry["mtime_ns"],
			"size": entry["size"],
			"sha256": entry["sha256"],
			"opened_at": entry["opened_at"],
			"last_synced_at": ls,
			"last_synced_label": ls_lbl,
			"sync_count": int(entry.get("sync_count", 0)),
			"is_locked": bool(entry.get("is_locked")),
		}

	def check_file_once(self, file_path: Path) -> dict[str, Any]:
		"""Tek bir izlenen dosyayı anında kontrol eder ve değişiklik varsa kapak/sürüm senkronizasyonunu çalıştırır."""
		resolved_key = str(file_path.resolve())
		with self._lock:
			entry = self._watched.get(resolved_key)
		if entry is None:
			return {
				"watching": False,
				"filename": file_path.name,
				"is_locked": has_office_lock_file(file_path),
				"sync_count": 0,
				"last_synced_at": "",
				"last_synced_label": "",
			}
		self._inspect_entry(entry)
		with self._lock:
			cur = self._watched.get(resolved_key, entry)
			return self._public_status(cur)

	def _inspect_entry(self, entry: dict[str, Any]) -> bool:
		p: Path = entry["path"]
		if not p.exists():
			return False
		locked_now = has_office_lock_file(p)
		try:
			st = p.stat()
		except OSError:
			return False

		if st.st_size <= 0:
			return False

		changed = False
		if st.st_mtime_ns != entry["mtime_ns"] or st.st_size != entry["size"]:
			# Office atomik kayıt/yeniden adlandırma adımının tamamlanmasına kısa süre tanı
			time.sleep(0.18)
			try:
				st2 = p.stat()
				if st2.st_size <= 0:
					return False
				new_bytes = p.read_bytes()
			except OSError:
				return False

			new_sha = hashlib.sha256(new_bytes).hexdigest()
			if new_sha != entry["sha256"]:
				prev_bytes = entry.get("last_snapshot_bytes")
				if prev_bytes:
					create_document_version_backup(
						p,
						entry["evrak_dir"],
						reason="office_sync",
						raw_bytes_override=prev_bytes,
					)
				now_iso = datetime.now().isoformat(timespec="seconds")
				with self._lock:
					entry["mtime_ns"] = st2.st_mtime_ns
					entry["size"] = st2.st_size
					entry["sha256"] = new_sha
					entry["last_snapshot_bytes"] = new_bytes if len(new_bytes) <= 25 * 1024 * 1024 else None
					entry["last_synced_at"] = now_iso
					entry["sync_count"] = int(entry.get("sync_count", 0)) + 1
					entry["is_locked"] = has_office_lock_file(p)
					pub = self._public_status(entry)
					cb = self._cover_callback
					win_holder = self._window_holder

				self._refresh_cover(p, entry["evrak_dir"], cb)
				self._notify_window(win_holder, pub)
				changed = True
			else:
				with self._lock:
					entry["mtime_ns"] = st2.st_mtime_ns
					entry["size"] = st2.st_size
					entry["is_locked"] = locked_now
		else:
			with self._lock:
				entry["is_locked"] = locked_now
		return changed

	@staticmethod
	def _refresh_cover(file_path: Path, evrak_dir: Path, cb: Callable[[Path], Any] | None) -> None:
		try:
			if callable(cb):
				cb(file_path)
				return
			import document_studio as dstudio
			thumb_dir = evrak_dir / ".thumbnails"
			thumb_dir.mkdir(parents=True, exist_ok=True)
			f_hash = hashlib.sha256(file_path.name.encode("utf-8")).hexdigest()[:16]
			thumb_path = thumb_dir / f"cov_v2_{f_hash}.jpg"
			dstudio.render_document_first_page_snapshot(file_path, output_jpg_path=thumb_path)
		except Exception:
			pass

	@staticmethod
	def _notify_window(win_holder: dict[str, Any] | None, status_payload: dict[str, Any]) -> None:
		if not win_holder:
			return
		win = win_holder.get("window")
		if win is None:
			return
		try:
			js_arg = json.dumps(status_payload, ensure_ascii=False)
			win.evaluate_js(
				f"window.__revirOnExternalOfficeSync && window.__revirOnExternalOfficeSync({js_arg})"
			)
		except Exception:
			pass

	def _poll_loop(self) -> None:
		while not self._stop_event.wait(1.2):
			with self._lock:
				items = list(self._watched.values())
			if not items:
				continue
			for entry in items:
				if self._stop_event.is_set():
					return
				try:
					self._inspect_entry(entry)
				except Exception:
					pass


_GLOBAL_OFFICE_SYNC = OfficeLiveSyncManager()


def get_office_live_sync_manager() -> OfficeLiveSyncManager:
	return _GLOBAL_OFFICE_SYNC


def open_evrak_in_system_app(
	evrak_dir: Path,
	filename: str,
	*,
	cover_callback: Callable[[Path], Any] | None = None,
	platform_override: str | None = None,
) -> dict[str, Any]:
	"""
	`evrak_dir` içindeki dosyayı güvenlik doğrulamasından geçirir, otomatik `.versions/` yedeğini alır,
	işletim sisteminin varsayılan masaüstü uygulamasında (Microsoft Word, Excel, PowerPoint, Acrobat vb.)
	açar ve canlı değişiklik izleyicisine kaydeder.
	"""
	try:
		target = resolve_safe_evrak_path(evrak_dir, filename, must_exist=True)
	except FileNotFoundError as exc:
		return {"ok": False, "error": str(exc)}
	except ValueError as exc:
		return {"ok": False, "error": str(exc)}

	create_document_version_backup(target, evrak_dir, reason="office_open")

	plat = str(platform_override or sys.platform or "").strip().lower()
	try:
		if plat.startswith("win"):
			startfile_fn = getattr(os, "startfile", None)
			if callable(startfile_fn):
				startfile_fn(str(target))
			else:
				subprocess.Popen(["cmd", "/c", "start", "", str(target)], close_fds=True)
		elif plat == "darwin":
			subprocess.Popen(["open", str(target)], close_fds=True)
		else:
			subprocess.Popen(["xdg-open", str(target)], close_fds=True)
	except Exception as exc:
		return {"ok": False, "error": f"Masaüstü uygulaması başlatılamadı: {exc}"}

	status = _GLOBAL_OFFICE_SYNC.watch_file(target, evrak_dir=evrak_dir, cover_callback=cover_callback)
	return {
		"ok": True,
		"filename": target.name,
		"path": str(target),
		"status": status,
	}


def get_office_app_button_label(ext: str) -> str:
	e = str(ext or "").lower()
	if e in (".docx", ".doc"):
		return "💻 Word'de Aç"
	if e in (".xlsx", ".xls", ".csv"):
		return "💻 Excel'de Aç"
	if e in (".pptx", ".ppt"):
		return "💻 PowerPoint'te Aç"
	if e == ".pdf":
		return "💻 PDF Okuyucuda Aç"
	return "💻 Sistem Uygulamasında Aç"


# ==============================================================================
# 4. ORTAK STÜDYO KLAVYE KISAYOLLARI VE CANLI SENKRONİZASYON İSTEMCİ BETİĞİ
# ==============================================================================

def build_studio_shell_script(*, fhash: str, filename: str, refresh_btn_key: str = "") -> str:
	"""
	Stüdyo penceresinde:
	- `Ctrl+S` / `Cmd+S`: Aktif stüdyodaki birincil kaydetme aksiyonunu tetikler
	- `Ctrl+F` / `Cmd+F`: Aktif stüdyodaki arama çubuğuna odaklanır
	- Gerçek Microsoft Office uygulamasında `Ctrl+S` yapıldığında (`__revirOnExternalOfficeSync`) canlı bildirim bandını gösterir
	"""
	cfg_json = json.dumps(
		{
			"fhash": fhash,
			"filename": filename,
			"refreshKey": refresh_btn_key,
		},
		ensure_ascii=False,
	)
	return f"""<script>
(function() {{
	var cfg = {cfg_json};
	var bannerId = "revir-office-sync-banner-" + cfg.fhash;

	window.__revirOnExternalOfficeSync = function(info) {{
		if (!info || info.filename !== cfg.filename) return;
		var b = document.getElementById(bannerId);
		if (b) {{
			b.style.display = "flex";
			var msgEl = b.querySelector("[data-sync-msg]");
			if (msgEl) {{
				msgEl.textContent = "🔄 Microsoft Office kaydı algılandı (" + (info.last_synced_label || "şimdi") + ") — Kapak güncellendi. Stüdyodaki görünümü tazelemek için 'Diskten Yenile' düğmesine tıklayın.";
			}}
		}}
	}};

	if (!window.__revirStudioShortcutsBound) {{
		window.__revirStudioShortcutsBound = true;
		document.addEventListener("keydown", function(ev) {{
			var modal = document.getElementById("revir-modal-backdrop");
			if (!modal || !modal.classList.contains("open")) return;
			var isMod = ev.ctrlKey || ev.metaKey;
			if (!isMod) return;
			var k = (ev.key || "").toLowerCase();

			if (k === "s") {{
				var customSave = modal.querySelector("[data-office-shortcut-save='1']");
				if (customSave) {{
					ev.preventDefault();
					customSave.click();
					return;
				}}
				var pySaveBtn = modal.querySelector(
					"button[data-key*='_sv_over_'], button[data-key*='pdf_save_over_'], button[data-key*='txt_sv_'], button[data-key*='pptx_sv_over_']"
				);
				if (pySaveBtn) {{
					ev.preventDefault();
					pySaveBtn.click();
					return;
				}}
			}} else if (k === "f") {{
				var findInp = modal.querySelector("[data-office-shortcut-find='1'], input[data-key*='_find_']");
				if (findInp) {{
					ev.preventDefault();
					var details = findInp.closest("details");
					if (details && !details.open) details.open = true;
					setTimeout(function() {{ findInp.focus(); if (findInp.select) findInp.select(); }}, 30);
				}}
			}}
		}});
	}}
}})();
</script>"""


# ==============================================================================
# 5. AŞAMA 2 — YAPI KORUYUCU EXCEL (.XLSX) MOTORU VE RIBBON SPREADSHEET EDİTÖRÜ
# ==============================================================================

import re as _re

_TR_TO_EN_FORMULA_FUNCS: tuple[tuple[str, str], ...] = (
	("BAĞ_DEĞ_DOLU_SAY", "COUNTA"),
	("BAG_DEG_DOLU_SAY", "COUNTA"),
	("BAĞ_DEĞ_SAY", "COUNT"),
	("ORTALAMA", "AVERAGE"),
	("TOPLA", "SUM"),
	("YUVARLA", "ROUND"),
	("EĞER", "IF"),
	("EGER", "IF"),
	("SAY", "COUNT"),
	("MİN", "MIN"),
	("MAK", "MAX"),
)


def normalize_excel_formula_for_ooxml(formula_str: str) -> str:
	"""
	Kullanıcının Türkçe (`=TOPLA(A1:A5)`, `=EĞER(A1>50; "Geçti"; "Kaldı")`) veya İngilizce yazdığı
	formülü OOXML (`.xlsx`) standardına (`=SUM(A1:A5)`, `=IF(A1>50, "Geçti", "Kaldı")`) çevirir.
	Tırnak içi metin sabitlerine dokunmaz.
	"""
	s = str(formula_str or "").strip()
	if not s.startswith("="):
		return s

	# Tırnak içi stringleri koruyarak fonksiyon adlarını ve ';' ayırıcılarını dönüştür
	parts = _re.split(r'("[^"]*")', s)
	out_parts: list[str] = []
	for idx, chunk in enumerate(parts):
		if idx % 2 == 1:
			out_parts.append(chunk)
			continue
		c = chunk
		for tr_fn, en_fn in _TR_TO_EN_FORMULA_FUNCS:
			c = _re.sub(rf"(?i)\b{_re.escape(tr_fn)}\s*\(", f"{en_fn}(", c)
		c = c.replace(";", ",")
		out_parts.append(c)
	return "".join(out_parts)


def excel_col_letter(col_idx_0: int) -> str:
	out = ""
	n = int(col_idx_0) + 1
	while n > 0:
		n, rem = divmod(n - 1, 26)
		out = chr(65 + rem) + out
	return out


def _extract_openpyxl_rgb_hex(color_obj: Any) -> str:
	if color_obj is None:
		return ""
	try:
		if getattr(color_obj, "type", None) == "rgb":
			rgb = str(getattr(color_obj, "rgb", "") or "").strip()
			if len(rgb) == 8 and rgb not in ("00000000",):
				# ARGB -> #RRGGBB (alfa 00 değilse veya tam renkse)
				alpha = rgb[:2].upper()
				hex6 = rgb[2:].upper()
				if alpha == "00" and hex6 == "000000":
					return ""
				return f"#{hex6}"
			if len(rgb) == 6:
				return f"#{rgb.upper()}"
	except Exception:
		pass
	return ""


def _border_code_from_openpyxl(border_obj: Any) -> str:
	if border_obj is None:
		return ""
	try:
		sides = [getattr(border_obj, k, None) for k in ("left", "right", "top", "bottom")]
		active = [s for s in sides if s is not None and getattr(s, "style", None)]
		if not active:
			return ""
		styles = {str(getattr(s, "style", "") or "") for s in active}
		if len(active) == 4:
			if any(st in ("medium", "thick", "double") for st in styles):
				return "thick"
			return "all"
		b_side = getattr(border_obj, "bottom", None)
		if b_side is not None and getattr(b_side, "style", None):
			return "bottom"
		return "all"
	except Exception:
		return ""


def _format_cell_display_val(val: Any, num_fmt: str = "") -> str:
	if val is None:
		return ""
	if isinstance(val, bool):
		return "DOĞRU" if val else "YANLIŞ"
	if hasattr(val, "strftime"):
		try:
			return val.strftime("%d.%m.%Y")
		except Exception:
			return str(val)
	if isinstance(val, float):
		nf = str(num_fmt or "")
		if "%" in nf:
			return f"%{val * 100:.1f}".replace(".", ",")
		if "₺" in nf or "#,##0" in nf:
			return f"{val:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".") + (" ₺" if "₺" in nf else "")
		if val.is_integer() and "0.0" not in nf:
			return str(int(val))
		return f"{val:.2f}".rstrip("0").rstrip(".") if "0.00" not in nf else f"{val:.2f}"
	return str(val)


def load_xlsx_workbook_model(
	file_path: Path,
	*,
	max_rows: int = 160,
	max_cols: int = 30,
) -> dict[str, Any]:
	"""
	Excel (`.xlsx`) dosyasını hücre koordinatları, ham formüller (`=SUM(...)`), görünür değerler,
	birleştirilmiş hücre aralıkları (`merged_cells`), yazı tipi, renk, dolgu, kenarlık, hizalama
	ve sütun/satır boyutlarıyla birlikte kayıpsız JSON modeline dönüştürür.
	"""
	import openpyxl

	wb_f = openpyxl.load_workbook(file_path, data_only=False)
	try:
		wb_v = openpyxl.load_workbook(file_path, data_only=True)
	except Exception:
		wb_v = None

	sheets_out: list[dict[str, Any]] = []
	try:
		for sname in wb_f.sheetnames:
			ws = wb_f[sname]
			ws_v = wb_v[sname] if (wb_v is not None and sname in wb_v.sheetnames) else None

			used_r = max(1, min(max_rows, int(ws.max_row or 1)))
			used_c = max(1, min(max_cols, int(ws.max_column or 1)))
			grid_rows = max(22, min(max_rows, used_r + 8))
			grid_cols = max(10, min(max_cols, used_c + 4))

			merges: list[dict[str, Any]] = []
			for rng in list(ws.merged_cells.ranges):
				r0, c0, r1, c1 = int(rng.min_row) - 1, int(rng.min_col) - 1, int(rng.max_row) - 1, int(rng.max_col) - 1
				if r0 < max_rows and c0 < max_cols:
					merges.append({
						"r0": r0,
						"c0": c0,
						"r1": min(max_rows - 1, r1),
						"c1": min(max_cols - 1, c1),
						"range": str(rng),
					})
					grid_rows = max(grid_rows, min(max_rows, r1 + 3))
					grid_cols = max(grid_cols, min(max_cols, c1 + 2))

			col_widths: dict[str, int] = {}
			for ci in range(grid_cols):
				ltr = excel_col_letter(ci)
				cd = ws.column_dimensions.get(ltr)
				w_char = getattr(cd, "width", None) if cd is not None else None
				if w_char and float(w_char) > 0:
					col_widths[str(ci)] = max(44, min(420, int(round(float(w_char) * 7.6 + 12))))

			row_heights: dict[str, int] = {}
			for ri in range(grid_rows):
				rd = ws.row_dimensions.get(ri + 1)
				h_pt = getattr(rd, "height", None) if rd is not None else None
				if h_pt and float(h_pt) > 0:
					row_heights[str(ri)] = max(20, min(220, int(round(float(h_pt) * 1.35))))

			cells: dict[str, dict[str, Any]] = {}
			for ri in range(min(grid_rows, int(ws.max_row or 1) + 2)):
				for ci in range(min(grid_cols, int(ws.max_column or 1) + 2)):
					cell = ws.cell(row=ri + 1, column=ci + 1)
					raw_v = cell.value
					disp_cell_v = ws_v.cell(row=ri + 1, column=ci + 1).value if ws_v is not None else raw_v

					style: dict[str, Any] = {}
					fnt = cell.font
					if fnt is not None:
						if fnt.name and str(fnt.name) not in ("Calibri",):
							style["ff"] = str(fnt.name)
						if fnt.size and abs(float(fnt.size) - 11.0) >= 0.5:
							style["fs"] = int(round(float(fnt.size)))
						if fnt.bold:
							style["b"] = True
						if fnt.italic:
							style["i"] = True
						if fnt.underline and str(fnt.underline) != "none":
							style["u"] = True
						fg_hex = _extract_openpyxl_rgb_hex(getattr(fnt, "color", None))
						if fg_hex and fg_hex not in ("#000000",):
							style["fg"] = fg_hex

					fill = cell.fill
					if fill is not None and getattr(fill, "fill_type", None) == "solid":
						bg_hex = _extract_openpyxl_rgb_hex(getattr(fill, "fgColor", None)) or _extract_openpyxl_rgb_hex(getattr(fill, "start_color", None))
						if bg_hex and bg_hex not in ("#FFFFFF", "#000000"):
							style["bg"] = bg_hex

					aln = cell.alignment
					if aln is not None:
						hz = str(getattr(aln, "horizontal", "") or "").lower()
						if hz in ("left", "center", "right"):
							style["al"] = hz
						if getattr(aln, "wrap_text", False):
							style["wr"] = True

					bd_code = _border_code_from_openpyxl(cell.border)
					if bd_code:
						style["bd"] = bd_code

					nf = str(cell.number_format or "")
					if nf and nf not in ("General", "@"):
						style["nf"] = nf

					if raw_v is None and not style:
						continue

					is_formula = isinstance(raw_v, str) and raw_v.startswith("=")
					if raw_v is None:
						v_str = ""
						d_str = ""
						v_type = "s"
					elif is_formula:
						v_str = raw_v
						d_str = _format_cell_display_val(disp_cell_v, nf) if (disp_cell_v is not None and not (isinstance(disp_cell_v, str) and disp_cell_v.startswith("="))) else ""
						v_type = "f"
					elif isinstance(raw_v, bool):
						v_str = "TRUE" if raw_v else "FALSE"
						d_str = _format_cell_display_val(raw_v, nf)
						v_type = "b"
					elif isinstance(raw_v, (int, float)):
						v_str = str(raw_v)
						d_str = _format_cell_display_val(raw_v, nf)
						v_type = "n"
					elif hasattr(raw_v, "strftime"):
						try:
							v_str = raw_v.strftime("%d.%m.%Y")
						except Exception:
							v_str = str(raw_v)
						d_str = v_str
						v_type = "d"
					else:
						v_str = str(raw_v)
						d_str = v_str
						v_type = "s"

					entry_c: dict[str, Any] = {"v": v_str, "d": d_str, "t": v_type}
					if style:
						entry_c["s"] = style
					cells[f"{ri},{ci}"] = entry_c

			is_land = str(getattr(ws.page_setup, "orientation", "") or "").lower() == "landscape"
			sheets_out.append({
				"name": sname,
				"orig_name": sname,
				"rows": grid_rows,
				"cols": grid_cols,
				"col_widths": col_widths,
				"row_heights": row_heights,
				"merges": merges,
				"cells": cells,
				"landscape": is_land,
			})
	finally:
		wb_f.close()
		if wb_v is not None:
			wb_v.close()

	return {
		"filename": file_path.name,
		"active_sheet": 0,
		"sheets": sheets_out,
	}


def _parse_typed_excel_input(raw_str: Any, num_fmt: str = "") -> Any:
	if raw_str is None:
		return None
	s = str(raw_str)
	if s == "":
		return None
	if s.startswith("="):
		return normalize_excel_formula_for_ooxml(s)
	s_strip = s.strip()
	if s_strip.upper() in ("TRUE", "DOĞRU"):
		return True
	if s_strip.upper() in ("FALSE", "YANLIŞ"):
		return False
	# Başında 0 olan telefon / okul no / TC gibi kodları string olarak koru
	if len(s_strip) > 1 and s_strip.startswith("0") and not s_strip.startswith(("0.", "0,")):
		return s
	if _re.match(r"^-?\d+$", s_strip) and len(s_strip) <= 14:
		try:
			return int(s_strip)
		except Exception:
			return s
	if _re.match(r"^-?\d+[.,]\d+$", s_strip) and len(s_strip) <= 16:
		try:
			return float(s_strip.replace(",", "."))
		except Exception:
			return s
	return s


def save_xlsx_workbook_model(
	src_path: Path,
	dest_path: Path,
	workbook_model: dict[str, Any],
	*,
	landscape: bool | None = None,
	signature_overlays: list[dict[str, Any]] | None = None,
) -> None:
	"""
	Düzenlenen Spreadsheet modelini mevcut çalışma kitabının şablonunu, grafiklerini ve dokunulmamış
	özelliklerini bozmadan `.xlsx` dosyasına yazar.
	"""
	import io as _io
	import openpyxl
	from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

	if dest_path.exists():
		create_document_version_backup(dest_path, reason="save")

	wb = openpyxl.load_workbook(src_path)
	try:
		sheets_spec = workbook_model.get("sheets") or []
		if not sheets_spec:
			wb.save(dest_path)
			return

		# 1. Silinen çalışma sayfalarını kaldır (en az 1 sayfa kalacak şekilde)
		kept_orig_names = {str(sh.get("orig_name") or "") for sh in sheets_spec if sh.get("orig_name")}
		for existing_nm in list(wb.sheetnames):
			if existing_nm not in kept_orig_names and len(wb.sheetnames) > 1:
				del wb[existing_nm]

		# Geçici isim çakışmalarını önlemek için yeniden adlandırılan sayfaları eşle
		ordered_ws_list = []
		for sh_idx, sh in enumerate(sheets_spec):
			target_nm = _re.sub(r'[:\\/?*\[\]]', "_", str(sh.get("name") or f"Sayfa{sh_idx + 1}").strip())[:31] or f"Sayfa{sh_idx + 1}"
			orig_nm = str(sh.get("orig_name") or "")
			copy_from = str(sh.get("copy_from") or "")

			if orig_nm and orig_nm in wb.sheetnames:
				ws = wb[orig_nm]
			elif copy_from and copy_from in wb.sheetnames:
				ws = wb.copy_worksheet(wb[copy_from])
			else:
				ws = wb.create_sheet(title=target_nm)

			if ws.title != target_nm:
				# Çakışma varsa benzersizleştir
				cand_nm = target_nm
				sfx = 2
				while cand_nm in wb.sheetnames and wb[cand_nm] is not ws:
					cand_nm = f"{target_nm[:27]}_{sfx}"
					sfx += 1
				ws.title = cand_nm

			ordered_ws_list.append((ws, sh))

		# Çalışma sayfası sırasını güncelle
		wb._sheets = [pair[0] for pair in ordered_ws_list]

		thin_side = Side(border_style="thin", color="94A3B8")
		thick_side = Side(border_style="medium", color="334155")
		border_presets = {
			"none": Border(),
			"all": Border(left=thin_side, right=thin_side, top=thin_side, bottom=thin_side),
			"bottom": Border(bottom=thin_side),
			"thick": Border(left=thick_side, right=thick_side, top=thick_side, bottom=thick_side),
		}

		for ws_idx, (ws, sh) in enumerate(ordered_ws_list):
			use_land = landscape if landscape is not None else sh.get("landscape")
			if use_land is not None:
				ws.page_setup.paperSize = ws.PAPERSIZE_A4
				ws.page_setup.orientation = ws.ORIENTATION_LANDSCAPE if use_land else ws.ORIENTATION_PORTRAIT

			max_model_r = int(sh.get("rows") or 40)
			max_model_c = int(sh.get("cols") or 12)

			# Birleştirilmiş hücreleri senkronize et (model sınırları içindekileri güncelle)
			for old_rng in list(ws.merged_cells.ranges):
				if (int(old_rng.min_row) - 1) < max_model_r and (int(old_rng.min_col) - 1) < max_model_c:
					try:
						ws.unmerge_cells(str(old_rng))
					except Exception:
						pass

			# Sütun genişlikleri ve satır yükseklikleri
			for ci_str, px_val in (sh.get("col_widths") or {}).items():
				try:
					ci = int(ci_str)
					px = float(px_val)
					if 0 <= ci < 200 and px > 20:
						ws.column_dimensions[excel_col_letter(ci)].width = round(max(4.5, (px - 12.0) / 7.6), 2)
				except Exception:
					pass

			for ri_str, px_val in (sh.get("row_heights") or {}).items():
				try:
					ri = int(ri_str)
					px = float(px_val)
					if 0 <= ri < 2000 and px > 12:
						ws.row_dimensions[ri + 1].height = round(max(12.0, px / 1.35), 1)
				except Exception:
					pass

			cells_map: dict[str, dict[str, Any]] = sh.get("cells") or {}
			full_rewrite = bool(sh.get("structure_changed"))

			if full_rewrite:
				clear_r = min(max(int(ws.max_row or 1), max_model_r), max_model_r + 15)
				clear_c = min(max(int(ws.max_column or 1), max_model_c), max_model_c + 10)
				for rr in range(1, clear_r + 1):
					for cc in range(1, clear_c + 1):
						c_obj = ws.cell(row=rr, column=cc)
						if not isinstance(c_obj, openpyxl.cell.cell.MergedCell):
							c_obj.value = None

			# Modelde açıkça temizlenen veya düzenlenen tüm hücreleri işle
			cleared_coords = set(sh.get("cleared_cells") or [])
			for rc_clear in cleared_coords:
				if rc_clear in cells_map:
					continue
				try:
					r_s, c_s = rc_clear.split(",", 1)
					ri, ci = int(r_s), int(c_s)
					cell = ws.cell(row=ri + 1, column=ci + 1)
					if not isinstance(cell, openpyxl.cell.cell.MergedCell):
						cell.value = None
				except Exception:
					pass

			for rc_key, c_spec in cells_map.items():
				try:
					r_s, c_s = rc_key.split(",", 1)
					ri, ci = int(r_s), int(c_s)
				except Exception:
					continue
				if ri < 0 or ci < 0:
					continue
				cell = ws.cell(row=ri + 1, column=ci + 1)
				if isinstance(cell, openpyxl.cell.cell.MergedCell):
					continue

				st_dict: dict[str, Any] = c_spec.get("s") or {}
				nf_val = str(st_dict.get("nf") or "")
				if "v" in c_spec:
					parsed_v = _parse_typed_excel_input(c_spec.get("v"), nf_val)
					cell.value = parsed_v

				if st_dict or c_spec.get("style_dirty"):
					cur_f = cell.font
					ff_name = str(st_dict.get("ff") or (cur_f.name if cur_f and cur_f.name else "Calibri"))
					fs_val = float(st_dict.get("fs") or (cur_f.size if cur_f and cur_f.size else 11.0))
					is_b = bool(st_dict["b"]) if "b" in st_dict else bool(cur_f.bold if cur_f else False)
					is_i = bool(st_dict["i"]) if "i" in st_dict else bool(cur_f.italic if cur_f else False)
					is_u = ("single" if st_dict.get("u") else None) if "u" in st_dict else (cur_f.underline if cur_f else None)
					fg_raw = str(st_dict.get("fg") or "").lstrip("#").upper()
					fg_col = f"FF{fg_raw}" if len(fg_raw) == 6 else (cur_f.color if cur_f else None)
					cell.font = Font(name=ff_name, size=fs_val, bold=is_b, italic=is_i, underline=is_u, color=fg_col)

					if "bg" in st_dict:
						bg_raw = str(st_dict.get("bg") or "").lstrip("#").upper()
						if len(bg_raw) == 6 and bg_raw != "FFFFFF":
							cell.fill = PatternFill(fill_type="solid", fgColor=f"FF{bg_raw}")
						else:
							cell.fill = PatternFill(fill_type=None)

					if "al" in st_dict or "wr" in st_dict:
						cur_a = cell.alignment
						hz_a = str(st_dict.get("al") or (cur_a.horizontal if cur_a else "") or "") or None
						wr_a = bool(st_dict.get("wr", cur_a.wrap_text if cur_a else False))
						vt_a = cur_a.vertical if cur_a else "center"
						cell.alignment = Alignment(horizontal=hz_a, vertical=vt_a, wrap_text=wr_a)

					if "bd" in st_dict:
						bd_k = str(st_dict.get("bd") or "none")
						if bd_k in border_presets:
							cell.border = border_presets[bd_k]

					if nf_val:
						cell.number_format = nf_val

			# Yeni birleştirilmiş hücre aralıklarını uygula
			for m_spec in (sh.get("merges") or []):
				try:
					r0, c0, r1, c1 = int(m_spec["r0"]), int(m_spec["c0"]), int(m_spec["r1"]), int(m_spec["c1"])
					if r1 >= r0 and c1 >= c0 and (r1 > r0 or c1 > c0):
						ws.merge_cells(start_row=r0 + 1, start_column=c0 + 1, end_row=r1 + 1, end_column=c1 + 1)
				except Exception:
					pass

			# Aktif sayfaya PNG imzaları ekle
			if ws_idx == int(workbook_model.get("active_sheet") or 0) and signature_overlays:
				from openpyxl.drawing.image import Image as XLImage
				import base64 as _b64

				max_used_r = max([1] + [int(k.split(",")[0]) + 1 for k, cv in cells_map.items() if str(cv.get("v") or "").strip()])
				for s_i, sig in enumerate(signature_overlays):
					sb_b64 = str(sig.get("signature_b64") or "").strip()
					if not sb_b64:
						continue
					try:
						sb = _b64.b64decode(sb_b64)
						xl_img = XLImage(_io.BytesIO(sb))
						xl_img.width = 145
						xl_img.height = 62
						col_anchor = max(1, min(10, int(round((float(sig.get("x0") or 260.0) / 842.0) * 8)) + 1))
						anchor = f"{excel_col_letter(col_anchor - 1)}{max_used_r + 2 + s_i * 4}"
						ws.add_image(xl_img, anchor)
					except Exception:
						pass

		wb.save(dest_path)
	finally:
		wb.close()


def render_xlsx_sheet_rich_table_html(
	sheet_model: dict[str, Any],
	*,
	include_grid_headers: bool = False,
) -> str:
	"""
	Tek bir Excel çalışma sayfası modelini birleştirilmiş hücreler (`rowspan`/`colspan`),
	arka plan dolgusu, yazı rengi, kalın/italik, hizalama ve kenarlıkları koruyarak HTML `<table>` üretir.
	"""
	cells_map: dict[str, dict[str, Any]] = sheet_model.get("cells") or {}
	merges: list[dict[str, Any]] = sheet_model.get("merges") or []
	col_widths: dict[str, int] = sheet_model.get("col_widths") or {}

	max_r = 0
	max_c = 0
	for rc_k, cv in cells_map.items():
		if str(cv.get("v") or "").strip() or cv.get("s"):
			r_i, c_i = (int(x) for x in rc_k.split(",", 1))
			max_r = max(max_r, r_i + 1)
			max_c = max(max_c, c_i + 1)
	for m in merges:
		max_r = max(max_r, int(m["r1"]) + 1)
		max_c = max(max_c, int(m["c1"]) + 1)

	if max_r == 0 or max_c == 0:
		return "<p style='color:#64748b;'>Bu çalışma sayfası boş.</p>"

	merge_anchors: dict[tuple[int, int], tuple[int, int]] = {}
	merged_hidden: set[tuple[int, int]] = set()
	for m in merges:
		r0, c0, r1, c1 = int(m["r0"]), int(m["c0"]), int(m["r1"]), int(m["c1"])
		merge_anchors[(r0, c0)] = (r1 - r0 + 1, c1 - c0 + 1)
		for rr in range(r0, r1 + 1):
			for cc in range(c0, c1 + 1):
				if (rr, cc) != (r0, c0):
					merged_hidden.add((rr, cc))

	colgroup = ["<colgroup>"]
	if include_grid_headers:
		colgroup.append("<col style='width:34px;'/>")
	for ci in range(max_c):
		w_px = int(col_widths.get(str(ci), 100))
		colgroup.append(f"<col style='width:{w_px}px;'/>")
	colgroup.append("</colgroup>")

	rows_html: list[str] = []
	if include_grid_headers:
		hdrs = ["<th style='background:#e2e8f0;color:#475569;text-align:center;font-size:8.5pt;'>#</th>"]
		for ci in range(max_c):
			hdrs.append(f"<th style='background:#f1f5f9;color:#475569;text-align:center;font-size:8.5pt;'>{excel_col_letter(ci)}</th>")
		rows_html.append(f"<thead><tr>{''.join(hdrs)}</tr></thead>")

	rows_html.append("<tbody>")
	for ri in range(max_r):
		tds: list[str] = []
		if include_grid_headers:
			tds.append(f"<td style='background:#f1f5f9;color:#64748b;text-align:center;font-weight:700;font-size:8.5pt;'>{ri + 1}</td>")
		for ci in range(max_c):
			if (ri, ci) in merged_hidden:
				continue
			span_attrs = ""
			if (ri, ci) in merge_anchors:
				rs, cs = merge_anchors[(ri, ci)]
				if rs > 1:
					span_attrs += f' rowspan="{rs}"'
				if cs > 1:
					span_attrs += f' colspan="{cs}"'

			c_obj = cells_map.get(f"{ri},{ci}") or {}
			disp = str(c_obj.get("d") if str(c_obj.get("d") or "") != "" else (c_obj.get("v") or ""))
			st = c_obj.get("s") or {}
			css_list = ["padding:4px 6px", "vertical-align:middle"]
			if st.get("ff"):
				css_list.append(f"font-family:{html.escape(str(st['ff']))},sans-serif")
			if st.get("fs"):
				css_list.append(f"font-size:{int(st['fs'])}pt")
			if st.get("b"):
				css_list.append("font-weight:700")
			if st.get("i"):
				css_list.append("font-style:italic")
			if st.get("u"):
				css_list.append("text-decoration:underline")
			if st.get("fg"):
				css_list.append(f"color:{html.escape(str(st['fg']))}")
			if st.get("bg"):
				css_list.append(f"background:{html.escape(str(st['bg']))}")
			if st.get("al"):
				css_list.append(f"text-align:{html.escape(str(st['al']))}")
			elif c_obj.get("t") == "n":
				css_list.append("text-align:right")
			bd = st.get("bd")
			if bd == "thick":
				css_list.append("border:1.6px solid #334155")
			elif bd == "bottom":
				css_list.append("border-bottom:1.4px solid #475569")
			else:
				css_list.append("border:1px solid #cbd5e1")

			tds.append(f'<td{span_attrs} style="{";".join(css_list)}">{html.escape(disp)}</td>')
		rows_html.append(f"<tr>{''.join(tds)}</tr>")
	rows_html.append("</tbody>")

	return (
		"<table style='width:100%;border-collapse:collapse;table-layout:auto;font-size:9.5pt;'>"
		+ "".join(colgroup)
		+ "".join(rows_html)
		+ "</table>"
	)


def build_xlsx_ribbon_editor_widget(
	*,
	widget_id: str,
	sync_key: str,
	workbook_model: dict[str, Any],
	default_copy_stem: str,
) -> tuple[str, str]:
	"""
	WebView2 / WebKit üzerinde %100 çevrimdışı çalışan, birleştirilmiş hücre, renk, kenarlık,
	`fx` Türkçe/İngilizce canlı formül hesaplayıcı, sürükle-boyutlandır sütunlar, `Ctrl+C`/`Ctrl+V`
	blok yapıştırma ve alt sayfa sekmeleri içeren tam donanımlı Excel Şerit (Ribbon) Editörü üretir.
	`(markup_html, script_html)` döndürür.
	"""
	esc_id = html.escape(widget_id, quote=True)
	esc_sync = html.escape(sync_key, quote=True)
	esc_stem = html.escape(default_copy_stem, quote=True)

	markup = f"""
<style>
.revir-field:has(input[data-key="{esc_sync}"]) {{ display: none !important; }}
.rx-xl-shell {{
	border: 1px solid var(--line, #cbd5e1);
	border-radius: 10px;
	background: var(--surface, #ffffff);
	box-shadow: 0 6px 20px rgba(15,23,42,0.08);
	overflow: hidden;
	display: flex;
	flex-direction: column;
	user-select: none;
}}
.rx-xl-ribbon {{
	background: linear-gradient(180deg, #f8fafc 0%, #f1f5f9 100%);
	border-bottom: 1px solid #cbd5e1;
	padding: 6px 10px;
	display: flex;
	flex-wrap: wrap;
	align-items: center;
	gap: 5px;
}}
.rx-xl-grp {{
	display: inline-flex;
	align-items: center;
	gap: 3px;
	padding-right: 7px;
	margin-right: 3px;
	border-right: 1px solid #cbd5e1;
}}
.rx-xl-grp:last-child {{ border-right: none; }}
.rx-xl-btn {{
	height: 28px;
	min-width: 28px;
	padding: 0 7px;
	border: 1px solid transparent;
	border-radius: 5px;
	background: transparent;
	color: #1e293b;
	font-size: 12px;
	font-weight: 600;
	cursor: pointer;
	display: inline-flex;
	align-items: center;
	justify-content: center;
	gap: 4px;
}}
.rx-xl-btn:hover {{ background: #e2e8f0; border-color: #cbd5e1; }}
.rx-xl-btn.active {{ background: #dcfce7; border-color: #16a34a; color: #14532d; }}
.rx-xl-btn.primary {{ background: #15803d; color: #ffffff; border-color: #166534; font-weight: 700; padding: 0 11px; }}
.rx-xl-btn.primary:hover {{ background: #166534; }}
.rx-xl-btn.sec {{ background: #ffffff; border-color: #cbd5e1; color: #0f172a; padding: 0 9px; }}
.rx-xl-btn.sec:hover {{ background: #f1f5f9; }}
.rx-xl-sel {{
	height: 28px;
	border: 1px solid #cbd5e1;
	border-radius: 5px;
	background: #ffffff;
	color: #0f172a;
	font-size: 12px;
	padding: 0 6px;
}}
.rx-xl-color {{
	width: 26px; height: 26px; padding: 1px; border: 1px solid #cbd5e1;
	border-radius: 5px; background: #ffffff; cursor: pointer;
}}
.rx-xl-fbar {{
	display: flex;
	align-items: center;
	gap: 6px;
	padding: 5px 10px;
	background: #ffffff;
	border-bottom: 1px solid #cbd5e1;
}}
.rx-xl-refbox {{
	width: 82px;
	height: 27px;
	border: 1px solid #cbd5e1;
	border-radius: 5px;
	background: #f8fafc;
	font-size: 12px;
	font-weight: 700;
	color: #0f172a;
	text-align: center;
	line-height: 25px;
	font-family: ui-monospace, monospace;
}}
.rx-xl-fx-lbl {{
	font-family: Georgia, serif;
	font-style: italic;
	font-weight: 700;
	color: #15803d;
	font-size: 14px;
	padding: 0 4px;
}}
.rx-xl-finp {{
	flex: 1;
	height: 28px;
	border: 1px solid #cbd5e1;
	border-radius: 5px;
	padding: 0 9px;
	font-size: 12.5px;
	font-family: ui-monospace, Menlo, Consolas, monospace;
	color: #0f172a;
	background: #ffffff;
}}
.rx-xl-finp:focus {{ outline: none; border-color: #16a34a; box-shadow: 0 0 0 2px rgba(22,163,74,0.16); }}
.rx-xl-viewport {{
	width: 100%;
	height: 520px;
	overflow: auto;
	background: #e2e8f0;
	position: relative;
	outline: none;
}}
.rx-xl-table {{
	border-collapse: separate;
	border-spacing: 0;
	background: #ffffff;
	table-layout: fixed;
}}
.rx-xl-corner {{
	position: sticky; top: 0; left: 0; z-index: 6;
	width: 40px; min-width: 40px; height: 25px;
	background: #e2e8f0; border-right: 1px solid #94a3b8; border-bottom: 1px solid #94a3b8;
}}
.rx-xl-chdr {{
	position: sticky; top: 0; z-index: 4;
	height: 25px;
	background: #f1f5f9;
	color: #334155;
	font-size: 11.5px;
	font-weight: 700;
	text-align: center;
	border-right: 1px solid #cbd5e1;
	border-bottom: 1px solid #94a3b8;
	position: sticky;
}}
.rx-xl-chdr.sel-col {{ background: #dcfce7; color: #14532d; border-bottom: 2px solid #16a34a; }}
.rx-xl-col-res {{
	position: absolute; top: 0; right: -2px; width: 6px; height: 100%;
	cursor: col-resize; z-index: 5;
}}
.rx-xl-col-res:hover {{ background: #16a34a; }}
.rx-xl-rhdr {{
	position: sticky; left: 0; z-index: 4;
	width: 40px; min-width: 40px;
	background: #f1f5f9;
	color: #475569;
	font-size: 11px;
	font-weight: 700;
	text-align: center;
	border-right: 1px solid #94a3b8;
	border-bottom: 1px solid #cbd5e1;
}}
.rx-xl-rhdr.sel-row {{ background: #dcfce7; color: #14532d; border-right: 2px solid #16a34a; }}
.rx-xl-cell {{
	border-right: 1px solid #e2e8f0;
	border-bottom: 1px solid #e2e8f0;
	padding: 2px 6px;
	font-size: 11pt;
	font-family: Calibri, "Segoe UI", Arial, sans-serif;
	color: #0f172a;
	background: #ffffff;
	white-space: nowrap;
	overflow: hidden;
	text-overflow: ellipsis;
	height: 25px;
	cursor: cell;
	position: relative;
}}
.rx-xl-cell.in-range {{
	background-color: rgba(22, 163, 74, 0.10) !important;
}}
.rx-xl-cell.active-anchor {{
	outline: 2px solid #15803d;
	outline-offset: -2px;
	z-index: 2;
}}
.rx-xl-inline-ed {{
	position: absolute; inset: 0; width: 100%; height: 100%;
	border: none; outline: 2px solid #15803d; padding: 2px 5px;
	font-size: inherit; font-family: inherit; background: #ffffff; color: #0f172a;
	z-index: 8;
}}
.rx-xl-bottombar {{
	display: flex;
	align-items: center;
	justify-content: space-between;
	gap: 8px;
	padding: 5px 10px;
	background: #f1f5f9;
	border-top: 1px solid #cbd5e1;
	flex-wrap: wrap;
}}
.rx-xl-tabs {{
	display: flex; align-items: center; gap: 4px; flex-wrap: wrap;
}}
.rx-xl-tab {{
	padding: 4px 12px;
	border: 1px solid #cbd5e1;
	border-radius: 6px 6px 3px 3px;
	background: #e2e8f0;
	color: #334155;
	font-size: 12px;
	font-weight: 700;
	cursor: pointer;
}}
.rx-xl-tab.active {{
	background: #ffffff;
	color: #15803d;
	border-bottom-color: #ffffff;
	box-shadow: 0 -2px 0 #16a34a inset;
}}
.rx-xl-stats {{
	font-size: 11.5px;
	font-weight: 600;
	color: #334155;
	display: flex;
	align-items: center;
	gap: 12px;
}}
</style>

<div id="{esc_id}" class="rx-xl-shell" data-sync-key="{esc_sync}">
	<div class="rx-xl-ribbon">
		<div class="rx-xl-grp">
			<button type="button" class="rx-xl-btn primary" data-act="save_over" data-office-shortcut-save="1" title="Mevcut Excel dosyasının üzerine biçim ve formülleri koruyarak kaydet (Ctrl+S)">💾 Kaydet</button>
			<input type="text" class="rx-xl-sel" data-copy-stem value="{esc_stem}" style="width:140px;" title="Farklı Kaydet / PDF Dosya Adı"/>
			<button type="button" class="rx-xl-btn sec" data-act="save_copy" title="Yeni Excel (.xlsx) kopyası olarak Evrak Deposuna kaydet">📊 Farklı Kaydet</button>
			<button type="button" class="rx-xl-btn sec" data-act="save_pdf" title="Birleştirilmiş hücreleri ve renkleri koruyarak A4 PDF olarak kaydet">📑 PDF</button>
		</div>
		<div class="rx-xl-grp">
			<button type="button" class="rx-xl-btn" data-act="undo" title="Geri Al (Ctrl+Z)">↩</button>
			<button type="button" class="rx-xl-btn" data-act="redo" title="Yinele (Ctrl+Y)">↪</button>
		</div>
		<div class="rx-xl-grp">
			<select class="rx-xl-sel" data-style-ff title="Yazı Tipi">
				<option value="Calibri">Calibri</option>
				<option value="Arial">Arial</option>
				<option value="Times New Roman">Times New Roman</option>
				<option value="Courier New">Courier New</option>
			</select>
			<select class="rx-xl-sel" data-style-fs title="Punto">
				<option value="8">8</option>
				<option value="9">9</option>
				<option value="10">10</option>
				<option value="11" selected>11</option>
				<option value="12">12</option>
				<option value="14">14</option>
				<option value="16">16</option>
				<option value="18">18</option>
				<option value="22">22</option>
			</select>
			<button type="button" class="rx-xl-btn" data-act="bold" title="Kalın (Ctrl+B)"><b>K</b></button>
			<button type="button" class="rx-xl-btn" data-act="italic" title="İtalik (Ctrl+I)"><i>T</i></button>
			<button type="button" class="rx-xl-btn" data-act="underline" title="Altı Çizili (Ctrl+U)"><u>A</u></button>
		</div>
		<div class="rx-xl-grp">
			<label style="font-size:11px;font-weight:700;color:#475569;display:inline-flex;align-items:center;gap:2px;" title="Yazı Rengi">
				A<input type="color" class="rx-xl-color" data-style-fg value="#0f172a"/>
			</label>
			<label style="font-size:11px;font-weight:700;color:#475569;display:inline-flex;align-items:center;gap:2px;" title="Hücre Dolgu Rengi">
				🪣<input type="color" class="rx-xl-color" data-style-bg value="#dcfce7"/>
			</label>
			<button type="button" class="rx-xl-btn" data-act="clear_bg" title="Dolgu Rengini Temizle">⬜</button>
			<select class="rx-xl-sel" data-style-bd title="Kenarlıklar">
				<option value="">Kenarlık...</option>
				<option value="all">⊞ Tüm Kenarlıklar</option>
				<option value="thick">⬛ Kalın Kutu</option>
				<option value="bottom">▁ Alt Kenarlık</option>
				<option value="none">✖ Kenarlık Yok</option>
			</select>
		</div>
		<div class="rx-xl-grp">
			<button type="button" class="rx-xl-btn" data-act="al_left" title="Sola Hizala">⬅</button>
			<button type="button" class="rx-xl-btn" data-act="al_center" title="Ortala">⬌</button>
			<button type="button" class="rx-xl-btn" data-act="al_right" title="Sağa Hizala">➡</button>
			<button type="button" class="rx-xl-btn" data-act="merge_toggle" title="Seçili Hücreleri Birleştir ve Ortala / Çöz">🔗 Birleştir</button>
		</div>
		<div class="rx-xl-grp">
			<select class="rx-xl-sel" data-style-nf title="Sayı Biçimi">
				<option value="General">Genel</option>
				<option value="0.00">1234,50 (Sayı)</option>
				<option value="#,##0.00 ₺">₺ Para Birimi</option>
				<option value="0.0%">% Yüzde</option>
				<option value="dd.mm.yyyy">Tarih</option>
			</select>
			<button type="button" class="rx-xl-btn" data-act="ins_row" title="Seçili satırın altına yeni satır ekle">+Satır</button>
			<button type="button" class="rx-xl-btn" data-act="del_row" title="Seçili satırı sil">-Satır</button>
			<button type="button" class="rx-xl-btn" data-act="ins_col" title="Seçili sütunun sağına yeni sütun ekle">+Sütun</button>
			<button type="button" class="rx-xl-btn" data-act="del_col" title="Seçili sütunu sil">-Sütun</button>
		</div>
		<div class="rx-xl-grp">
			<button type="button" class="rx-xl-btn" data-act="sum_auto" title="Otomatik Toplam (=TOPLA) ekle">∑ Topla</button>
			<input type="text" class="rx-xl-sel" data-find-inp data-office-shortcut-find="1" placeholder="🔍 Hücrede bul..." style="width:118px;"/>
		</div>
	</div>

	<div class="rx-xl-fbar">
		<div class="rx-xl-refbox" data-ref-box>A1</div>
		<span class="rx-xl-fx-lbl">fx</span>
		<input type="text" class="rx-xl-finp" data-formula-inp placeholder="Değer veya formül yazın: örn. =TOPLA(B2:B15), =ORTALAMA(C2:C10), =EĞER(D2>=50; &quot;Normal&quot;; &quot;İzlem&quot;)"/>
	</div>

	<div class="rx-xl-viewport" tabindex="0" data-viewport></div>

	<div class="rx-xl-bottombar">
		<div class="rx-xl-tabs" data-sheet-tabs></div>
		<div style="display:flex;align-items:center;gap:4px;">
			<button type="button" class="rx-xl-btn sec" data-act="add_sheet" title="Yeni Çalışma Sayfası Ekle">➕ Sayfa</button>
			<button type="button" class="rx-xl-btn sec" data-act="ren_sheet" title="Aktif Sayfanın Adını Değiştir">✏️ Adlandır</button>
			<button type="button" class="rx-xl-btn sec" data-act="dup_sheet" title="Aktif Sayfayı Kopyala">📋 Çoğalt</button>
			<button type="button" class="rx-xl-btn sec" data-act="del_sheet" title="Aktif Sayfayı Sil">🗑️ Sil</button>
		</div>
		<div class="rx-xl-stats" data-stats-bar>Hazır</div>
	</div>
</div>
"""

	model_json = json.dumps(workbook_model, ensure_ascii=False).replace("</", "<\\/")
	script = f"""<script>
(function() {{
	var root = document.getElementById({json.dumps(widget_id)});
	if (!root || root.dataset.xlBound === "1") return;
	root.dataset.xlBound = "1";

	var syncKey = root.dataset.syncKey;
	var wb = {model_json};
	if (!wb.sheets || !wb.sheets.length) {{
		wb.sheets = [{{ name: "Sayfa1", rows: 25, cols: 10, col_widths: {{}}, row_heights: {{}}, merges: [], cells: {{}} }}];
	}}
	wb.active_sheet = wb.active_sheet || 0;

	var viewport = root.querySelector("[data-viewport]");
	var refBox = root.querySelector("[data-ref-box]");
	var fInp = root.querySelector("[data-formula-inp]");
	var tabsWrap = root.querySelector("[data-sheet-tabs]");
	var statsBar = root.querySelector("[data-stats-bar]");
	var copyStemInp = root.querySelector("[data-copy-stem]");
	var findInp = root.querySelector("[data-find-inp]");

	var sel = {{ r0: 0, c0: 0, r1: 0, c1: 0, ar: 0, ac: 0 }};
	var isSelecting = false;
	var inlineEditor = null;
	var undoStack = [];
	var redoStack = [];

	function curSheet() {{ return wb.sheets[wb.active_sheet] || wb.sheets[0]; }}

	function colLetter(idx) {{
		var out = "", n = idx + 1;
		while (n > 0) {{
			var rem = (n - 1) % 26;
			out = String.fromCharCode(65 + rem) + out;
			n = Math.floor((n - 1) / 26);
		}}
		return out;
	}}

	function parseCellRef(ref) {{
		var m = /^\\$?([A-Za-z]+)\\$?(\\d+)$/.exec((ref || "").trim());
		if (!m) return null;
		var letters = m[1].toUpperCase(), col = 0;
		for (var i = 0; i < letters.length; i++) col = col * 26 + (letters.charCodeAt(i) - 64);
		return {{ r: parseInt(m[2], 10) - 1, c: col - 1 }};
	}}

	function snapshotUndo() {{
		undoStack.push(JSON.stringify(wb));
		if (undoStack.length > 35) undoStack.shift();
		redoStack = [];
	}}

	function doUndo() {{
		if (!undoStack.length) return;
		redoStack.push(JSON.stringify(wb));
		wb = JSON.parse(undoStack.pop());
		recalcAll();
		renderAll();
	}}

	function doRedo() {{
		if (!redoStack.length) return;
		undoStack.push(JSON.stringify(wb));
		wb = JSON.parse(redoStack.pop());
		recalcAll();
		renderAll();
	}}

	function findMergeAt(sh, r, c) {{
		var ms = sh.merges || [];
		for (var i = 0; i < ms.length; i++) {{
			var m = ms[i];
			if (r >= m.r0 && r <= m.r1 && c >= m.c0 && c <= m.c1) return m;
		}}
		return null;
	}}

	// Çevrimdışı Türkçe & İngilizce Excel Formül Hesaplayıcı
	function evalCellNum(sh, r, c, visited) {{
		var k = r + "," + c;
		var cell = sh.cells[k];
		if (!cell || cell.v === undefined || cell.v === null || cell.v === "") return 0;
		var val = evalCellValue(sh, r, c, visited);
		var n = typeof val === "number" ? val : parseFloat(String(val).replace(",", "."));
		return isNaN(n) ? 0 : n;
	}}

	function expandRangeValues(sh, aRef, bRef, visited) {{
		var p1 = parseCellRef(aRef), p2 = parseCellRef(bRef);
		if (!p1 || !p2) return [];
		var r0 = Math.min(p1.r, p2.r), r1 = Math.max(p1.r, p2.r);
		var c0 = Math.min(p1.c, p2.c), c1 = Math.max(p1.c, p2.c);
		var arr = [];
		for (var rr = r0; rr <= r1; rr++) {{
			for (var cc = c0; cc <= c1; cc++) {{
				var cell = sh.cells[rr + "," + cc];
				if (cell && String(cell.v || "").trim() !== "") {{
					arr.push(evalCellValue(sh, rr, cc, visited));
				}}
			}}
		}}
		return arr;
	}}

	function splitTopLevelArgs(argStr) {{
		var out = [], cur = "", depth = 0, inQ = false;
		for (var i = 0; i < argStr.length; i++) {{
			var ch = argStr[i];
			if (ch === '"') {{ inQ = !inQ; cur += ch; continue; }}
			if (!inQ) {{
				if (ch === "(") depth++;
				else if (ch === ")") depth--;
				else if ((ch === "," || ch === ";") && depth === 0) {{ out.push(cur.trim()); cur = ""; continue; }}
			}}
			cur += ch;
		}}
		if (cur.trim() !== "") out.push(cur.trim());
		return out;
	}}

	function evalFormulaExpr(sh, expr, visited) {{
		var s = (expr || "").trim();
		if (!s) return "";
		if (s.charAt(0) === '"' && s.charAt(s.length - 1) === '"' && s.length >= 2) {{
			return s.slice(1, -1);
		}}
		// Üst seviye fonksiyon çağrısı mı? Örn: SUM(A1:A5) veya IF(A1>10; "Evet"; "Hayır")
		var fnMatch = /^([A-Za-zÇĞİÖŞÜçğıöşü_]+)\\((.*)\\)$/.exec(s);
		if (fnMatch) {{
			// Parantez dengesini doğrula (örn: SUM(A1:A2)+SUM(B1:B2) tek fonksiyon değildir)
			var inner = fnMatch[2], d = 0, balanced = true, q = false;
			for (var i = 0; i < inner.length; i++) {{
				if (inner[i] === '"') q = !q;
				else if (!q && inner[i] === "(") d++;
				else if (!q && inner[i] === ")") {{ d--; if (d < 0) {{ balanced = false; break; }} }}
			}}
			if (balanced && d === 0) {{
				var fn = fnMatch[1].toUpperCase();
				var args = splitTopLevelArgs(inner);
				if (fn === "IF" || fn === "EĞER" || fn === "EGER") {{
					var cond = evalCondition(sh, args[0] || "0", visited);
					return cond ? evalFormulaExpr(sh, args[1] || '""', visited) : evalFormulaExpr(sh, args[2] || '""', visited);
				}}
				var nums = [], rawItems = [];
				args.forEach(function(a) {{
					var rm = /^\\$?([A-Za-z]+\\$?\\d+)\\s*:\\s*\\$?([A-Za-z]+\\$?\\d+)$/.exec(a);
					if (rm) {{
						expandRangeValues(sh, rm[1], rm[2], visited).forEach(function(v) {{
							rawItems.push(v);
							var nv = typeof v === "number" ? v : parseFloat(String(v).replace(",", "."));
							if (!isNaN(nv)) nums.push(nv);
						}});
					}} else {{
						var v1 = evalFormulaExpr(sh, a, visited);
						rawItems.push(v1);
						var nv1 = typeof v1 === "number" ? v1 : parseFloat(String(v1).replace(",", "."));
						if (!isNaN(nv1)) nums.push(nv1);
					}}
				}});
				if (fn === "SUM" || fn === "TOPLA") return nums.reduce(function(acc, x) {{ return acc + x; }}, 0);
				if (fn === "AVERAGE" || fn === "ORTALAMA") return nums.length ? (nums.reduce(function(acc, x) {{ return acc + x; }}, 0) / nums.length) : 0;
				if (fn === "COUNT" || fn === "SAY") return nums.length;
				if (fn === "COUNTA" || fn === "BAĞ_DEĞ_DOLU_SAY" || fn === "BAG_DEG_DOLU_SAY") return rawItems.filter(function(x) {{ return String(x).trim() !== ""; }}).length;
				if (fn === "MIN" || fn === "MİN") return nums.length ? Math.min.apply(null, nums) : 0;
				if (fn === "MAX" || fn === "MAK") return nums.length ? Math.max.apply(null, nums) : 0;
				if (fn === "ROUND" || fn === "YUVARLA") {{
					var base = nums[0] || 0, dec = Math.max(0, Math.round(nums[1] || 0));
					var p = Math.pow(10, dec);
					return Math.round(base * p) / p;
				}}
			}}
		}}

		// İç içe fonksiyonları önce değerlerine indirge
		var guard = 0;
		while (guard++ < 15) {{
			var sub = /([A-Za-zÇĞİÖŞÜçğıöşü_]+)\\(([^()"]*(?:"[^"]*"[^()"]*)*)\\)/.exec(s);
			if (!sub) break;
			var subVal = evalFormulaExpr(sh, sub[0], visited);
			var rep = typeof subVal === "number" ? String(subVal) : ('"' + String(subVal) + '"');
			s = s.slice(0, sub.index) + rep + s.slice(sub.index + sub[0].length);
		}}

		// Tekil hücre referanslarını sayısal değerleriyle değiştir
		var arith = s.replace(/\\$?[A-Za-z]+\\$?\\d+/g, function(ref) {{
			var pr = parseCellRef(ref);
			if (!pr) return "0";
			return "(" + String(evalCellNum(sh, pr.r, pr.c, visited)) + ")";
		}}).replace(/\\^/g, "**");

		if (/^[0-9.+\\-*/()%\\s]+$/.test(arith)) {{
			try {{
				var res = Function('"use strict"; return (' + arith + ');')();
				if (typeof res === "number" && isFinite(res)) return Math.round(res * 1000000) / 1000000;
				return "#SAYI!";
			}} catch (_e) {{
				return "#FORMÜL!";
			}}
		}}
		return s;
	}}

	function evalCondition(sh, condStr, visited) {{
		var ops = [">=", "<=", "<>", "!=", "=", ">", "<"];
		for (var i = 0; i < ops.length; i++) {{
			var op = ops[i];
			var idx = condStr.indexOf(op);
			if (idx > 0) {{
				var lv = evalFormulaExpr(sh, condStr.slice(0, idx), visited);
				var rv = evalFormulaExpr(sh, condStr.slice(idx + op.length), visited);
				var ln = parseFloat(String(lv).replace(",", ".")), rn = parseFloat(String(rv).replace(",", "."));
				var bothNum = !isNaN(ln) && !isNaN(rn);
				var a = bothNum ? ln : String(lv), b = bothNum ? rn : String(rv);
				if (op === ">=") return a >= b;
				if (op === "<=") return a <= b;
				if (op === "<>" || op === "!=") return a !== b;
				if (op === "=") return a === b;
				if (op === ">") return a > b;
				if (op === "<") return a < b;
			}}
		}}
		return Boolean(evalFormulaExpr(sh, condStr, visited));
	}}

	function formatDisplay(val, st) {{
		if (val === null || val === undefined || val === "") return "";
		var nf = (st && st.nf) ? String(st.nf) : "";
		var num = typeof val === "number" ? val : (/^-?\\d+(\\.\\d+)?$/.test(String(val).trim()) ? parseFloat(val) : NaN);
		if (!isNaN(num)) {{
			if (nf.indexOf("%") >= 0) return "%" + (num * 100).toFixed(1).replace(".", ",");
			if (nf.indexOf("₺") >= 0) return num.toLocaleString("tr-TR", {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }}) + " ₺";
			if (nf === "0.00") return num.toLocaleString("tr-TR", {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }});
			return Number.isInteger(num) ? String(num) : String(Math.round(num * 10000) / 10000).replace(".", ",");
		}}
		return String(val);
	}}

	function evalCellValue(sh, r, c, visited) {{
		var k = r + "," + c;
		var cell = sh.cells[k];
		if (!cell || cell.v === undefined || cell.v === null) return "";
		var raw = String(cell.v);
		if (raw.charAt(0) !== "=") {{
			var n = /^-?\\d+(\\.\\d+)?$/.test(raw.trim()) && !(raw.trim().length > 1 && raw.trim().charAt(0) === "0" && raw.trim().charAt(1) !== ".") ? parseFloat(raw) : NaN;
			return !isNaN(n) ? n : raw;
		}}
		visited = visited || {{}};
		if (visited[k]) return "#DÖNGÜ!";
		var nextVis = Object.assign({{}}, visited);
		nextVis[k] = true;
		return evalFormulaExpr(sh, raw.slice(1), nextVis);
	}}

	function recalcAll() {{
		var sh = curSheet();
		Object.keys(sh.cells).forEach(function(k) {{
			var c = sh.cells[k];
			if (!c) return;
			var parts = k.split(",");
			var r = parseInt(parts[0], 10), col = parseInt(parts[1], 10);
			var raw = String(c.v === undefined ? "" : c.v);
			if (raw.charAt(0) === "=") {{
				var val = evalCellValue(sh, r, col, {{}});
				c.d = formatDisplay(val, c.s);
				c.t = "f";
			}} else {{
				c.d = formatDisplay(raw, c.s);
			}}
		}});
	}}

	function updateFormulaBarAndStats() {{
		var sh = curSheet();
		var rMin = Math.min(sel.r0, sel.r1), rMax = Math.max(sel.r0, sel.r1);
		var cMin = Math.min(sel.c0, sel.c1), cMax = Math.max(sel.c0, sel.c1);
		if (rMin === rMax && cMin === cMax) {{
			refBox.textContent = colLetter(rMin >= 0 ? cMin : 0) + (rMin + 1);
		}} else {{
			refBox.textContent = colLetter(cMin) + (rMin + 1) + ":" + colLetter(cMax) + (rMax + 1);
		}}
		var acCell = sh.cells[sel.ar + "," + sel.ac];
		fInp.value = acCell && acCell.v !== undefined ? String(acCell.v) : "";

		// Ribbon durumunu aktif hücreye göre güncelle
		var st = (acCell && acCell.s) ? acCell.s : {{}};
		root.querySelector('[data-act="bold"]').classList.toggle("active", !!st.b);
		root.querySelector('[data-act="italic"]').classList.toggle("active", !!st.i);
		root.querySelector('[data-act="underline"]').classList.toggle("active", !!st.u);
		root.querySelector("[data-style-ff]").value = st.ff || "Calibri";
		root.querySelector("[data-style-fs]").value = String(st.fs || 11);
		root.querySelector("[data-style-nf]").value = st.nf || "General";

		// Seçili aralık özet istatistikleri (Sayı, Toplam, Ortalama)
		var countNonEmpty = 0, nums = [];
		for (var rr = rMin; rr <= rMax; rr++) {{
			for (var cc = cMin; cc <= cMax; cc++) {{
				var cObj = sh.cells[rr + "," + cc];
				if (cObj && String(cObj.v || "").trim() !== "") {{
					countNonEmpty++;
					var v = evalCellValue(sh, rr, cc, {{}});
					var nv = typeof v === "number" ? v : parseFloat(String(v).replace(",", "."));
					if (!isNaN(nv)) nums.push(nv);
				}}
			}}
		}}
		if (nums.length >= 2) {{
			var sum = nums.reduce(function(a, b) {{ return a + b; }}, 0);
			var avg = sum / nums.length;
			statsBar.innerHTML = "<span>Dolu: <b>" + countNonEmpty + "</b></span>" +
				"<span>Ort: <b>" + (Math.round(avg * 100) / 100).toLocaleString("tr-TR") + "</b></span>" +
				"<span>Toplam: <b>" + (Math.round(sum * 100) / 100).toLocaleString("tr-TR") + "</b></span>";
		}} else {{
			statsBar.textContent = sh.name + " · " + sh.rows + " satır × " + sh.cols + " sütun" + (sh.merges && sh.merges.length ? (" · " + sh.merges.length + " birleşik alan") : "");
		}}
	}}

	function paintSelectionClasses() {{
		var rMin = Math.min(sel.r0, sel.r1), rMax = Math.max(sel.r0, sel.r1);
		var cMin = Math.min(sel.c0, sel.c1), cMax = Math.max(sel.c0, sel.c1);
		viewport.querySelectorAll(".rx-xl-cell").forEach(function(td) {{
			var r = parseInt(td.dataset.r, 10), c = parseInt(td.dataset.c, 10);
			var rs = parseInt(td.dataset.rs || "1", 10), cs = parseInt(td.dataset.cs || "1", 10);
			var overlaps = (r <= rMax && (r + rs - 1) >= rMin && c <= cMax && (c + cs - 1) >= cMin);
			td.classList.toggle("in-range", overlaps);
			td.classList.toggle("active-anchor", r === sel.ar && c === sel.ac);
		}});
		viewport.querySelectorAll(".rx-xl-chdr").forEach(function(th) {{
			var c = parseInt(th.dataset.col, 10);
			th.classList.toggle("sel-col", c >= cMin && c <= cMax);
		}});
		viewport.querySelectorAll(".rx-xl-rhdr").forEach(function(th) {{
			var r = parseInt(th.dataset.row, 10);
			th.classList.toggle("sel-row", r >= rMin && r <= rMax);
		}});
		updateFormulaBarAndStats();
	}}

	function renderSheetTabs() {{
		tabsWrap.innerHTML = "";
		wb.sheets.forEach(function(sh, idx) {{
			var btn = document.createElement("button");
			btn.type = "button";
			btn.className = "rx-xl-tab" + (idx === wb.active_sheet ? " active" : "");
			btn.textContent = "📑 " + sh.name;
			btn.addEventListener("click", function() {{
				commitInlineEdit();
				wb.active_sheet = idx;
				sel = {{ r0: 0, c0: 0, r1: 0, c1: 0, ar: 0, ac: 0 }};
				recalcAll();
				renderAll();
			}});
			btn.addEventListener("dblclick", function() {{
				renameActiveSheet();
			}});
			tabsWrap.appendChild(btn);
		}});
	}}

	function renderGrid() {{
		var sh = curSheet();
		var mergeAnchors = {{}}, mergeHidden = {{}};
		(sh.merges || []).forEach(function(m) {{
			mergeAnchors[m.r0 + "," + m.c0] = {{ rs: m.r1 - m.r0 + 1, cs: m.c1 - m.c0 + 1 }};
			for (var rr = m.r0; rr <= m.r1; rr++) {{
				for (var cc = m.c0; cc <= m.c1; cc++) {{
					if (rr !== m.r0 || cc !== m.c0) mergeHidden[rr + "," + cc] = m;
				}}
			}}
		}});

		var qFind = (findInp.value || "").trim().toLowerCase();
		var htmlParts = ['<table class="rx-xl-table"><thead><tr><th class="rx-xl-corner"></th>'];
		for (var ci = 0; ci < sh.cols; ci++) {{
			var cw = (sh.col_widths && sh.col_widths[String(ci)]) ? sh.col_widths[String(ci)] : 104;
			htmlParts.push('<th class="rx-xl-chdr" data-col="' + ci + '" style="width:' + cw + 'px;min-width:' + cw + 'px;">' + colLetter(ci) + '<span class="rx-xl-col-res" data-col-res="' + ci + '"></span></th>');
		}}
		htmlParts.push("</tr></thead><tbody>");

		for (var ri = 0; ri < sh.rows; ri++) {{
			var rh = (sh.row_heights && sh.row_heights[String(ri)]) ? sh.row_heights[String(ri)] : 25;
			htmlParts.push('<tr><th class="rx-xl-rhdr" data-row="' + ri + '" style="height:' + rh + 'px;">' + (ri + 1) + "</th>");
			for (var cj = 0; cj < sh.cols; cj++) {{
				var key = ri + "," + cj;
				if (mergeHidden[key]) continue;
				var ma = mergeAnchors[key];
				var spanAttr = "";
				var rs = 1, cs = 1;
				if (ma) {{
					rs = ma.rs; cs = ma.cs;
					if (rs > 1) spanAttr += ' rowspan="' + rs + '"';
					if (cs > 1) spanAttr += ' colspan="' + cs + '"';
				}}
				var cell = sh.cells[key] || {{}};
				var st = cell.s || {{}};
				var disp = cell.d !== undefined && cell.d !== "" ? String(cell.d) : String(cell.v === undefined ? "" : cell.v);
				var css = ["height:" + rh + "px"];
				if (st.ff) css.push("font-family:'" + st.ff.replace(/'/g, "") + "',sans-serif");
				if (st.fs) css.push("font-size:" + st.fs + "pt");
				if (st.b) css.push("font-weight:700");
				if (st.i) css.push("font-style:italic");
				if (st.u) css.push("text-decoration:underline");
				if (st.fg) css.push("color:" + st.fg);
				if (st.bg) css.push("background-color:" + st.bg);
				if (st.al) css.push("text-align:" + st.al);
				else if (cell.t === "n" || (cell.t === "f" && /^-?[\\d.,%₺\\s]+$/.test(disp))) css.push("text-align:right");
				if (st.wr) css.push("white-space:normal");
				if (st.bd === "all") css.push("border:1px solid #64748b");
				else if (st.bd === "thick") css.push("border:2px solid #1e293b");
				else if (st.bd === "bottom") css.push("border-bottom:2px solid #334155");

				if (qFind && disp.toLowerCase().indexOf(qFind) >= 0) {{
					css.push("box-shadow:inset 0 0 0 2px #f59e0b");
				}}

				var escDisp = disp.replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;");
				htmlParts.push('<td class="rx-xl-cell" data-r="' + ri + '" data-c="' + cj + '" data-rs="' + rs + '" data-cs="' + cs + '"' + spanAttr + ' style="' + css.join(";") + '">' + escDisp + "</td>");
			}}
			htmlParts.push("</tr>");
		}}
		htmlParts.push("</tbody></table>");
		viewport.innerHTML = htmlParts.join("");
		paintSelectionClasses();
	}}

	function renderAll() {{
		renderSheetTabs();
		renderGrid();
	}}

	function setCellRawValue(sh, r, c, rawVal) {{
		var k = r + "," + c;
		var strVal = String(rawVal === null || rawVal === undefined ? "" : rawVal);
		if (strVal === "") {{
			if (sh.cells[k]) {{
				if (sh.cells[k].s && Object.keys(sh.cells[k].s).length) {{
					sh.cells[k].v = "";
					sh.cells[k].d = "";
				}} else {{
					delete sh.cells[k];
				}}
			}}
			sh.cleared_cells = sh.cleared_cells || [];
			if (sh.cleared_cells.indexOf(k) < 0) sh.cleared_cells.push(k);
			return;
		}}
		if (!sh.cells[k]) sh.cells[k] = {{ v: strVal, d: strVal, t: "s" }};
		else sh.cells[k].v = strVal;
	}}

	function startInlineEdit(initialChar) {{
		if (inlineEditor) commitInlineEdit();
		var sh = curSheet();
		var td = viewport.querySelector('.rx-xl-cell[data-r="' + sel.ar + '"][data-c="' + sel.ac + '"]');
		if (!td) return;
		var curObj = sh.cells[sel.ar + "," + sel.ac];
		var startVal = initialChar !== undefined ? initialChar : (curObj && curObj.v !== undefined ? String(curObj.v) : "");

		var inp = document.createElement("input");
		inp.type = "text";
		inp.className = "rx-xl-inline-ed";
		inp.value = startVal;
		td.appendChild(inp);
		inlineEditor = {{ inp: inp, r: sel.ar, c: sel.ac }};
		inp.focus();
		if (initialChar === undefined) inp.select();
		else inp.setSelectionRange(inp.value.length, inp.value.length);

		inp.addEventListener("input", function() {{ fInp.value = inp.value; }});
		inp.addEventListener("keydown", function(ev) {{
			if (ev.key === "Enter") {{
				ev.preventDefault();
				ev.stopPropagation();
				commitInlineEdit();
				moveSelection(1, 0);
			}} else if (ev.key === "Tab") {{
				ev.preventDefault();
				ev.stopPropagation();
				commitInlineEdit();
				moveSelection(0, ev.shiftKey ? -1 : 1);
			}} else if (ev.key === "Escape") {{
				ev.preventDefault();
				ev.stopPropagation();
				cancelInlineEdit();
			}}
		}});
	}}

	function commitInlineEdit() {{
		if (!inlineEditor) return;
		var ed = inlineEditor;
		inlineEditor = null;
		var newVal = ed.inp.value;
		if (ed.inp.parentNode) ed.inp.parentNode.removeChild(ed.inp);
		var sh = curSheet();
		var oldVal = (sh.cells[ed.r + "," + ed.c] && sh.cells[ed.r + "," + ed.c].v !== undefined) ? String(sh.cells[ed.r + "," + ed.c].v) : "";
		if (newVal !== oldVal) {{
			snapshotUndo();
			setCellRawValue(sh, ed.r, ed.c, newVal);
			recalcAll();
			renderGrid();
		}}
	}}

	function cancelInlineEdit() {{
		if (!inlineEditor) return;
		var ed = inlineEditor;
		inlineEditor = null;
		if (ed.inp.parentNode) ed.inp.parentNode.removeChild(ed.inp);
		updateFormulaBarAndStats();
	}}

	function moveSelection(dr, dc) {{
		var sh = curSheet();
		var nr = Math.max(0, Math.min(sh.rows - 1, sel.ar + dr));
		var nc = Math.max(0, Math.min(sh.cols - 1, sel.ac + dc));
		var m = findMergeAt(sh, nr, nc);
		if (m) {{ nr = m.r0; nc = m.c0; }}
		sel = {{ r0: nr, c0: nc, r1: nr, c1: nc, ar: nr, ac: nc }};
		paintSelectionClasses();
		var td = viewport.querySelector('.rx-xl-cell[data-r="' + nr + '"][data-c="' + nc + '"]');
		if (td && td.scrollIntoView) td.scrollIntoView({{ block: "nearest", inline: "nearest" }});
	}}

	function applyStyleToRange(mutator) {{
		commitInlineEdit();
		snapshotUndo();
		var sh = curSheet();
		var rMin = Math.min(sel.r0, sel.r1), rMax = Math.max(sel.r0, sel.r1);
		var cMin = Math.min(sel.c0, sel.c1), cMax = Math.max(sel.c0, sel.c1);
		for (var r = rMin; r <= rMax; r++) {{
			for (var c = cMin; c <= cMax; c++) {{
				var k = r + "," + c;
				if (!sh.cells[k]) sh.cells[k] = {{ v: "", d: "", t: "s", s: {{}} }};
				if (!sh.cells[k].s) sh.cells[k].s = {{}};
				sh.cells[k].style_dirty = true;
				mutator(sh.cells[k].s, r, c);
			}}
		}}
		recalcAll();
		renderGrid();
	}}

	function toggleMergeSelection() {{
		commitInlineEdit();
		var sh = curSheet();
		var rMin = Math.min(sel.r0, sel.r1), rMax = Math.max(sel.r0, sel.r1);
		var cMin = Math.min(sel.c0, sel.c1), cMax = Math.max(sel.c0, sel.c1);
		sh.merges = sh.merges || [];
		// Seçimle kesişen birleştirme var mı? Varsa çöz
		var kept = [], removed = 0;
		sh.merges.forEach(function(m) {{
			var hit = !(m.r1 < rMin || m.r0 > rMax || m.c1 < cMin || m.c0 > cMax);
			if (hit) removed++;
			else kept.push(m);
		}});
		snapshotUndo();
		if (removed > 0) {{
			sh.merges = kept;
		}} else if (rMax > rMin || cMax > cMin) {{
			sh.merges.push({{ r0: rMin, c0: cMin, r1: rMax, c1: cMax }});
			var anchorK = rMin + "," + cMin;
			if (!sh.cells[anchorK]) sh.cells[anchorK] = {{ v: "", d: "", t: "s", s: {{}} }};
			sh.cells[anchorK].s = sh.cells[anchorK].s || {{}};
			sh.cells[anchorK].s.al = "center";
			sh.cells[anchorK].style_dirty = true;
		}}
		renderGrid();
	}}

	function mutateRowsOrCols(mode) {{
		commitInlineEdit();
		snapshotUndo();
		var sh = curSheet();
		sh.structure_changed = true;
		var nextCells = {{}};
		if (mode === "ins_row") {{
			var atR = Math.max(sel.r0, sel.r1) + 1;
			sh.rows += 1;
			Object.keys(sh.cells).forEach(function(k) {{
				var p = k.split(","), r = parseInt(p[0], 10), c = parseInt(p[1], 10);
				nextCells[(r >= atR ? r + 1 : r) + "," + c] = sh.cells[k];
			}});
			(sh.merges || []).forEach(function(m) {{ if (m.r0 >= atR) {{ m.r0++; m.r1++; }} else if (m.r1 >= atR) m.r1++; }});
		}} else if (mode === "del_row" && sh.rows > 2) {{
			var delR = sel.ar;
			sh.rows -= 1;
			Object.keys(sh.cells).forEach(function(k) {{
				var p = k.split(","), r = parseInt(p[0], 10), c = parseInt(p[1], 10);
				if (r === delR) return;
				nextCells[(r > delR ? r - 1 : r) + "," + c] = sh.cells[k];
			}});
			sh.merges = (sh.merges || []).filter(function(m) {{ return !(m.r0 === delR && m.r1 === delR); }}).map(function(m) {{
				if (m.r0 > delR) {{ m.r0--; m.r1--; }} else if (m.r1 >= delR) m.r1--;
				return m;
			}});
		}} else if (mode === "ins_col") {{
			var atC = Math.max(sel.c0, sel.c1) + 1;
			sh.cols += 1;
			Object.keys(sh.cells).forEach(function(k) {{
				var p = k.split(","), r = parseInt(p[0], 10), c = parseInt(p[1], 10);
				nextCells[r + "," + (c >= atC ? c + 1 : c)] = sh.cells[k];
			}});
			(sh.merges || []).forEach(function(m) {{ if (m.c0 >= atC) {{ m.c0++; m.c1++; }} else if (m.c1 >= atC) m.c1++; }});
		}} else if (mode === "del_col" && sh.cols > 2) {{
			var delC = sel.ac;
			sh.cols -= 1;
			Object.keys(sh.cells).forEach(function(k) {{
				var p = k.split(","), r = parseInt(p[0], 10), c = parseInt(p[1], 10);
				if (c === delC) return;
				nextCells[r + "," + (c > delC ? c - 1 : c)] = sh.cells[k];
			}});
			sh.merges = (sh.merges || []).filter(function(m) {{ return !(m.c0 === delC && m.c1 === delC); }}).map(function(m) {{
				if (m.c0 > delC) {{ m.c0--; m.c1--; }} else if (m.c1 >= delC) m.c1--;
				return m;
			}});
		}} else {{
			return;
		}}
		sh.cells = nextCells;
		recalcAll();
		renderGrid();
	}}

	function renameActiveSheet() {{
		var sh = curSheet();
		var nv = window.prompt("Çalışma sayfası adı:", sh.name);
		if (nv && nv.trim()) {{
			snapshotUndo();
			sh.name = nv.trim().slice(0, 31);
			renderSheetTabs();
			updateFormulaBarAndStats();
		}}
	}}

	// Fare ile Hücre Seçimi ve Sütun Genişliği Sürükleme
	var colResize = null;
	viewport.addEventListener("mousedown", function(ev) {{
		var resEl = ev.target.closest ? ev.target.closest("[data-col-res]") : null;
		if (resEl) {{
			ev.preventDefault();
			var ci = parseInt(resEl.dataset.colRes, 10);
			var th = viewport.querySelector('.rx-xl-chdr[data-col="' + ci + '"]');
			colResize = {{ ci: ci, startX: ev.clientX, startW: th ? th.getBoundingClientRect().width : 104 }};
			return;
		}}
		var td = ev.target.closest ? ev.target.closest(".rx-xl-cell") : null;
		if (!td) return;
		if (inlineEditor && ev.target === inlineEditor.inp) return;
		commitInlineEdit();
		var r = parseInt(td.dataset.r, 10), c = parseInt(td.dataset.c, 10);
		if (ev.shiftKey) {{
			sel.r1 = r; sel.c1 = c;
		}} else {{
			sel = {{ r0: r, c0: c, r1: r, c1: c, ar: r, ac: c }};
			isSelecting = true;
		}}
		paintSelectionClasses();
		viewport.focus();
	}});

	window.addEventListener("mousemove", function(ev) {{
		if (colResize) {{
			var nw = Math.max(46, Math.min(420, Math.round(colResize.startW + (ev.clientX - colResize.startX))));
			var sh = curSheet();
			sh.col_widths = sh.col_widths || {{}};
			sh.col_widths[String(colResize.ci)] = nw;
			var th = viewport.querySelector('.rx-xl-chdr[data-col="' + colResize.ci + '"]');
			if (th) {{ th.style.width = nw + "px"; th.style.minWidth = nw + "px"; }}
			return;
		}}
		if (!isSelecting) return;
		var td = ev.target && ev.target.closest ? ev.target.closest(".rx-xl-cell") : null;
		if (td) {{
			sel.r1 = parseInt(td.dataset.r, 10);
			sel.c1 = parseInt(td.dataset.c, 10);
			paintSelectionClasses();
		}}
	}});

	window.addEventListener("mouseup", function() {{
		isSelecting = false;
		colResize = null;
	}});

	viewport.addEventListener("dblclick", function(ev) {{
		var td = ev.target.closest ? ev.target.closest(".rx-xl-cell") : null;
		if (td) startInlineEdit();
	}});

	// Klavye Gezinme, Kısayollar ve Kopyala/Yapıştır (Gerçek Excel Uyumlu TSV)
	viewport.addEventListener("keydown", function(ev) {{
		if (inlineEditor) return;
		var mod = ev.ctrlKey || ev.metaKey;
		var k = ev.key;
		if (mod && (k === "z" || k === "Z")) {{ ev.preventDefault(); doUndo(); return; }}
		if (mod && (k === "y" || k === "Y")) {{ ev.preventDefault(); doRedo(); return; }}
		if (mod && (k === "b" || k === "B")) {{ ev.preventDefault(); root.querySelector('[data-act="bold"]').click(); return; }}
		if (mod && (k === "i" || k === "I")) {{ ev.preventDefault(); root.querySelector('[data-act="italic"]').click(); return; }}
		if (mod && (k === "u" || k === "U")) {{ ev.preventDefault(); root.querySelector('[data-act="underline"]').click(); return; }}

		if (k === "ArrowDown") {{ ev.preventDefault(); moveSelection(1, 0); return; }}
		if (k === "ArrowUp") {{ ev.preventDefault(); moveSelection(-1, 0); return; }}
		if (k === "ArrowRight") {{ ev.preventDefault(); moveSelection(0, 1); return; }}
		if (k === "ArrowLeft") {{ ev.preventDefault(); moveSelection(0, -1); return; }}
		if (k === "Tab") {{ ev.preventDefault(); moveSelection(0, ev.shiftKey ? -1 : 1); return; }}
		if (k === "Enter") {{ ev.preventDefault(); startInlineEdit(); return; }}
		if (k === "F2") {{ ev.preventDefault(); startInlineEdit(); return; }}
		if (k === "Delete" || k === "Backspace") {{
			ev.preventDefault();
			snapshotUndo();
			var sh = curSheet();
			var rMin = Math.min(sel.r0, sel.r1), rMax = Math.max(sel.r0, sel.r1);
			var cMin = Math.min(sel.c0, sel.c1), cMax = Math.max(sel.c0, sel.c1);
			for (var r = rMin; r <= rMax; r++) for (var c = cMin; c <= cMax; c++) setCellRawValue(sh, r, c, "");
			recalcAll();
			renderGrid();
			return;
		}}
		if (!mod && !ev.altKey && k.length === 1) {{
			ev.preventDefault();
			startInlineEdit(k);
		}}
	}});

	viewport.addEventListener("copy", function(ev) {{
		if (inlineEditor) return;
		var sh = curSheet();
		var rMin = Math.min(sel.r0, sel.r1), rMax = Math.max(sel.r0, sel.r1);
		var cMin = Math.min(sel.c0, sel.c1), cMax = Math.max(sel.c0, sel.c1);
		var lines = [];
		for (var r = rMin; r <= rMax; r++) {{
			var rowVals = [];
			for (var c = cMin; c <= cMax; c++) {{
				var cell = sh.cells[r + "," + c];
				rowVals.push(cell ? String(cell.d !== undefined && cell.d !== "" ? cell.d : (cell.v || "")) : "");
			}}
			lines.push(rowVals.join("\\t"));
		}}
		if (ev.clipboardData) {{
			ev.clipboardData.setData("text/plain", lines.join("\\n"));
			ev.preventDefault();
		}}
	}});

	viewport.addEventListener("paste", function(ev) {{
		if (inlineEditor) return;
		var txt = ev.clipboardData ? ev.clipboardData.getData("text/plain") : "";
		if (!txt) return;
		ev.preventDefault();
		snapshotUndo();
		var sh = curSheet();
		var rows = txt.replace(/\\r\\n/g, "\\n").replace(/\\r/g, "\\n").split("\\n");
		if (rows.length > 1 && rows[rows.length - 1] === "") rows.pop();
		rows.forEach(function(line, dr) {{
			var cols = line.split("\\t");
			cols.forEach(function(val, dc) {{
				var tr = sel.ar + dr, tc = sel.ac + dc;
				if (tr >= sh.rows) sh.rows = tr + 4;
				if (tc >= sh.cols) sh.cols = tc + 2;
				setCellRawValue(sh, tr, tc, val);
			}});
		}});
		recalcAll();
		renderGrid();
	}});

	// Formül Çubuğu Etkileşimi
	fInp.addEventListener("keydown", function(ev) {{
		if (ev.key === "Enter") {{
			ev.preventDefault();
			snapshotUndo();
			setCellRawValue(curSheet(), sel.ar, sel.ac, fInp.value);
			recalcAll();
			renderGrid();
			moveSelection(1, 0);
			viewport.focus();
		}} else if (ev.key === "Escape") {{
			ev.preventDefault();
			updateFormulaBarAndStats();
			viewport.focus();
		}}
	}});

	findInp.addEventListener("input", function() {{ renderGrid(); }});

	// Şerit Menü (Ribbon) Buton Aksiyonları
	root.addEventListener("click", function(ev) {{
		var btn = ev.target.closest ? ev.target.closest("[data-act]") : null;
		if (!btn) return;
		var act = btn.dataset.act;
		var sh = curSheet();
		if (act === "undo") doUndo();
		else if (act === "redo") doRedo();
		else if (act === "bold") {{
			var curB = !!(sh.cells[sel.ar + "," + sel.ac] && sh.cells[sel.ar + "," + sel.ac].s && sh.cells[sel.ar + "," + sel.ac].s.b);
			applyStyleToRange(function(s) {{ s.b = !curB; }});
		}} else if (act === "italic") {{
			var curI = !!(sh.cells[sel.ar + "," + sel.ac] && sh.cells[sel.ar + "," + sel.ac].s && sh.cells[sel.ar + "," + sel.ac].s.i);
			applyStyleToRange(function(s) {{ s.i = !curI; }});
		}} else if (act === "underline") {{
			var curU = !!(sh.cells[sel.ar + "," + sel.ac] && sh.cells[sel.ar + "," + sel.ac].s && sh.cells[sel.ar + "," + sel.ac].s.u);
			applyStyleToRange(function(s) {{ s.u = !curU; }});
		}} else if (act === "clear_bg") applyStyleToRange(function(s) {{ s.bg = ""; }});
		else if (act === "al_left") applyStyleToRange(function(s) {{ s.al = "left"; }});
		else if (act === "al_center") applyStyleToRange(function(s) {{ s.al = "center"; }});
		else if (act === "al_right") applyStyleToRange(function(s) {{ s.al = "right"; }});
		else if (act === "merge_toggle") toggleMergeSelection();
		else if (act === "ins_row" || act === "del_row" || act === "ins_col" || act === "del_col") mutateRowsOrCols(act);
		else if (act === "sum_auto") {{
			commitInlineEdit();
			snapshotUndo();
			var rEnd = Math.max(0, sel.ar - 1);
			var rStart = 0;
			for (var rr = rEnd; rr >= 0; rr--) {{
				var cObj = sh.cells[rr + "," + sel.ac];
				if (!cObj || String(cObj.v || "").trim() === "") {{ rStart = rr + 1; break; }}
			}}
			if (rStart > rEnd) rStart = Math.max(0, rEnd);
			var colL = colLetter(sel.ac);
			setCellRawValue(sh, sel.ar, sel.ac, "=TOPLA(" + colL + (rStart + 1) + ":" + colL + (rEnd + 1) + ")");
			recalcAll();
			renderGrid();
		}} else if (act === "add_sheet") {{
			commitInlineEdit();
			snapshotUndo();
			var nIdx = wb.sheets.length + 1;
			wb.sheets.push({{ name: "Sayfa" + nIdx, orig_name: "", rows: 25, cols: 10, col_widths: {{}}, row_heights: {{}}, merges: [], cells: {{}} }});
			wb.active_sheet = wb.sheets.length - 1;
			sel = {{ r0: 0, c0: 0, r1: 0, c1: 0, ar: 0, ac: 0 }};
			renderAll();
		}} else if (act === "ren_sheet") renameActiveSheet();
		else if (act === "dup_sheet") {{
			commitInlineEdit();
			snapshotUndo();
			var clone = JSON.parse(JSON.stringify(sh));
			clone.copy_from = sh.orig_name || "";
			clone.orig_name = "";
			clone.name = (sh.name + "_Kopya").slice(0, 31);
			wb.sheets.push(clone);
			wb.active_sheet = wb.sheets.length - 1;
			renderAll();
		}} else if (act === "del_sheet") {{
			if (wb.sheets.length <= 1) {{ window.alert("Çalışma kitabında en az 1 sayfa bulunmalıdır."); return; }}
			if (!window.confirm("'" + sh.name + "' sayfasını silmek istediğinize emin misiniz?")) return;
			snapshotUndo();
			wb.sheets.splice(wb.active_sheet, 1);
			wb.active_sheet = Math.max(0, wb.active_sheet - 1);
			renderAll();
		}} else if (act === "save_over" || act === "save_copy" || act === "save_pdf") {{
			commitInlineEdit();
			if (window.__revirFieldChange && syncKey) {{
				window.__revirFieldChange(syncKey, JSON.stringify({{
					op: act,
					copy_stem: copyStemInp ? copyStemInp.value : "",
					workbook: wb
				}}));
			}}
		}}
	}});

	root.querySelector("[data-style-ff]").addEventListener("change", function(ev) {{
		applyStyleToRange(function(s) {{ s.ff = ev.target.value; }});
	}});
	root.querySelector("[data-style-fs]").addEventListener("change", function(ev) {{
		var v = parseInt(ev.target.value, 10) || 11;
		applyStyleToRange(function(s) {{ s.fs = v; }});
	}});
	root.querySelector("[data-style-fg]").addEventListener("input", function(ev) {{
		applyStyleToRange(function(s) {{ s.fg = ev.target.value; }});
	}});
	root.querySelector("[data-style-bg]").addEventListener("input", function(ev) {{
		applyStyleToRange(function(s) {{ s.bg = ev.target.value; }});
	}});
	root.querySelector("[data-style-bd]").addEventListener("change", function(ev) {{
		var v = ev.target.value;
		if (!v) return;
		applyStyleToRange(function(s) {{ s.bd = v; }});
		ev.target.value = "";
	}});
	root.querySelector("[data-style-nf]").addEventListener("change", function(ev) {{
		applyStyleToRange(function(s) {{ s.nf = ev.target.value; }});
	}});

	recalcAll();
	renderAll();
}})();
</script>"""
	return markup, script


# ==============================================================================
# 6. AŞAMA 3 — ZENGİN WORD (.DOCX) <-> HTML ÇİFT YÖNLÜ MOTORU VE A4 ŞERİT EDİTÖRÜ
# ==============================================================================

import base64 as _base64
import io as _io_mod
from html.parser import HTMLParser as _HTMLParser

_DOCX_HIGHLIGHT_HEX: dict[str, str] = {
	"YELLOW": "#FEF08A",
	"GREEN": "#BBF7D0",
	"CYAN": "#A5F3FC",
	"MAGENTA": "#F5D0FE",
	"BLUE": "#BFDBFE",
	"RED": "#FECACA",
	"PINK": "#FBCFE8",
	"TURQUOISE": "#99F6E4",
	"BRIGHT_GREEN": "#86EFAC",
	"GRAY_25": "#E2E8F0",
	"GRAY_50": "#CBD5E1",
}


def _css_rgb_to_hex(color_str: str) -> str:
	s = str(color_str or "").strip()
	if not s:
		return ""
	if s.startswith("#"):
		h = s[1:].strip()
		if len(h) == 3:
			h = "".join(ch * 2 for ch in h)
		return f"#{h.upper()}" if len(h) == 6 else ""
	m = _re.match(r"rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)", s, _re.IGNORECASE)
	if m:
		r, g, b = (max(0, min(255, int(m.group(i)))) for i in (1, 2, 3))
		return f"#{r:02X}{g:02X}{b:02X}"
	return ""


def _extract_docx_run_images_b64(run_obj: Any, doc_part: Any) -> list[tuple[str, str, int]]:
	"""Run XML içindeki gömülü görselleri `(mime, b64_str, width_px)` listesi olarak çıkarır."""
	out: list[tuple[str, str, int]] = []
	try:
		r_el = run_obj._r
		# EMU -> px (914400 EMU = 1 inch = 96 px -> 1 px = 9525 EMU)
		width_px = 0
		for ext_el in r_el.iter():
			if ext_el.tag.endswith("}extent"):
				cx = ext_el.attrib.get("cx")
				if cx and str(cx).isdigit():
					width_px = max(24, min(680, int(round(int(cx) / 9525.0))))
					break
		for blip in r_el.iter():
			if blip.tag.endswith("}blip"):
				for attr_k, attr_v in blip.attrib.items():
					if attr_k.endswith("}embed") and attr_v in doc_part.related_parts:
						part = doc_part.related_parts[attr_v]
						blob = part.blob
						mime = str(getattr(part, "content_type", "") or "image/png")
						b64 = _base64.b64encode(blob).decode("ascii")
						out.append((mime, b64, width_px or 180))
	except Exception:
		pass
	return out


def _docx_paragraph_to_html(p: Any, doc_part: Any) -> tuple[str, str]:
	"""
	`python-docx` Paragraph nesnesini `(kind, html_str)` çiftine çevirir.
	`kind`: `'ul'`, `'ol'`, `'page_break'` veya `'block'`.
	"""
	from docx.enum.text import WD_ALIGN_PARAGRAPH

	# Sayfa sonu kontrolü
	has_page_break = False
	try:
		for br in p._p.iter():
			if br.tag.endswith("}br") and any(v == "page" for k, v in br.attrib.items() if k.endswith("type")):
				has_page_break = True
				break
	except Exception:
		pass

	st_name = str(p.style.name if p.style else "Normal")
	st_low = st_name.lower()

	# Madde işaretli / numaralı liste algılama
	is_bullet = ("list bullet" in st_low or "madde" in st_low)
	is_number = ("list number" in st_low or "numara" in st_low)
	if not is_bullet and not is_number:
		try:
			pPr = p._p.pPr
			if pPr is not None and pPr.numPr is not None:
				is_bullet = True
		except Exception:
			pass

	align_map = {
		WD_ALIGN_PARAGRAPH.LEFT: "left",
		WD_ALIGN_PARAGRAPH.CENTER: "center",
		WD_ALIGN_PARAGRAPH.RIGHT: "right",
		WD_ALIGN_PARAGRAPH.JUSTIFY: "justify",
	}
	al_css = align_map.get(p.alignment, "")
	p_styles: list[str] = []
	if al_css:
		p_styles.append(f"text-align:{al_css}")
	try:
		ls = p.paragraph_format.line_spacing
		if isinstance(ls, (int, float)) and 0.9 <= float(ls) <= 3.5:
			p_styles.append(f"line-height:{float(ls):.2f}")
	except Exception:
		pass

	runs_html: list[str] = []
	for r in p.runs:
		imgs = _extract_docx_run_images_b64(r, doc_part)
		for mime, b64, w_px in imgs:
			runs_html.append(
				f'<img src="data:{mime};base64,{b64}" data-docx-img="1" style="width:{w_px}px;max-width:100%;height:auto;vertical-align:middle;" />'
			)
		txt = r.text or ""
		if not txt:
			continue
		esc = html.escape(txt).replace("\n", "<br/>")
		r_css: list[str] = []
		fnt = r.font
		if fnt is not None:
			if fnt.name:
				r_css.append(f"font-family:'{html.escape(str(fnt.name))}',sans-serif")
			if fnt.size is not None:
				try:
					pt_v = round(float(fnt.size.pt), 1)
					r_css.append(f"font-size:{pt_v:g}pt")
				except Exception:
					pass
			try:
				if fnt.color is not None and fnt.color.rgb is not None:
					r_css.append(f"color:#{str(fnt.color.rgb)}")
			except Exception:
				pass
			try:
				if fnt.highlight_color is not None:
					hl_nm = str(getattr(fnt.highlight_color, "name", "") or "").upper()
					if hl_nm in _DOCX_HIGHLIGHT_HEX:
						r_css.append(f"background-color:{_DOCX_HIGHLIGHT_HEX[hl_nm]}")
			except Exception:
				pass

		node = esc
		if r_css:
			node = f'<span style="{";".join(r_css)}">{node}</span>'
		if getattr(r, "strike", False) or (fnt and fnt.strike):
			node = f"<s>{node}</s>"
		if r.underline:
			node = f"<u>{node}</u>"
		if r.italic:
			node = f"<em>{node}</em>"
		if r.bold:
			node = f"<strong>{node}</strong>"
		runs_html.append(node)

	inner = "".join(runs_html)
	if not inner and has_page_break:
		return "page_break", '<hr class="rx-page-break" data-page-break="1" contenteditable="false"/>'
	if not inner:
		inner = "<br/>"

	style_attr = f' style="{";".join(p_styles)}"' if p_styles else ""
	if is_bullet:
		return "ul", f"<li{style_attr}>{inner}</li>"
	if is_number:
		return "ol", f"<li{style_attr}>{inner}</li>"

	if "heading 1" in st_low or st_low == "title":
		tag = "h1"
	elif "heading 2" in st_low:
		tag = "h2"
	elif "heading 3" in st_low:
		tag = "h3"
	elif "quote" in st_low:
		tag = "blockquote"
	else:
		tag = "p"

	out_block = f"<{tag}{style_attr}>{inner}</{tag}>"
	if has_page_break:
		out_block += '<hr class="rx-page-break" data-page-break="1" contenteditable="false"/>'
	return "block", out_block


def _docx_table_to_html(tbl: Any, doc_part: Any) -> str:
	from docx.text.paragraph import Paragraph

	rows = list(tbl.rows)
	if not rows:
		return ""

	# Her satırdaki gerçek XML _tc hücrelerini çıkararak yatay (colspan) ve dikey (rowspan) birleştirmeleri koru
	grid_tcs: list[list[Any]] = [[c._tc for c in r.cells] for r in rows]
	n_rows = len(grid_tcs)
	n_cols = max((len(r) for r in grid_tcs), default=0)
	if n_cols == 0:
		return ""

	visited_tcs: set[int] = set()
	trs_html: list[str] = []
	for ri in range(n_rows):
		row_cells = rows[ri].cells
		row_tcs = grid_tcs[ri]
		tds: list[str] = []
		ci = 0
		while ci < len(row_tcs):
			tc = row_tcs[ci]
			tc_id = id(tc)
			if tc_id in visited_tcs:
				ci += 1
				continue
			visited_tcs.add(tc_id)

			# Yatay birleştirme (aynı satırda ardışık aynı _tc referansı)
			colspan = 1
			while (ci + colspan) < len(row_tcs) and id(row_tcs[ci + colspan]) == tc_id:
				colspan += 1

			# Dikey birleştirme (alt satırlarda aynı sütunda aynı _tc referansı)
			rowspan = 1
			while (ri + rowspan) < n_rows and ci < len(grid_tcs[ri + rowspan]) and id(grid_tcs[ri + rowspan][ci]) == tc_id:
				rowspan += 1

			cell_obj = row_cells[ci]
			c_paras_html: list[str] = []
			for cp in cell_obj.paragraphs:
				_, ph = _docx_paragraph_to_html(cp, doc_part)
				c_paras_html.append(ph)

			bg_css = ""
			try:
				tcPr = tc.tcPr
				if tcPr is not None:
					for shd in tcPr.iter():
						if shd.tag.endswith("}shd"):
							fill_v = next((v for k, v in shd.attrib.items() if k.endswith("fill")), "")
							if len(fill_v) == 6 and fill_v.upper() not in ("AUTO", "FFFFFF"):
								bg_css = f"background-color:#{fill_v.upper()};"
							break
			except Exception:
				pass

			span_s = ""
			if colspan > 1:
				span_s += f' colspan="{colspan}"'
			if rowspan > 1:
				span_s += f' rowspan="{rowspan}"'
			tag_c = "th" if ri == 0 and not bg_css else "td"
			tds.append(f'<{tag_c}{span_s} style="border:1px solid #94a3b8;padding:5px 8px;{bg_css}">{"".join(c_paras_html) or "<p><br/></p>"}</{tag_c}>')
			ci += colspan
		trs_html.append(f"<tr>{''.join(tds)}</tr>")

	return f'<table class="rx-docx-tbl" style="width:100%;border-collapse:collapse;margin:10px 0;"><tbody>{"".join(trs_html)}</tbody></table>'


def load_docx_rich_model(file_path: Path) -> dict[str, Any]:
	"""
	Word (`.docx`) belgesini paragraf/run biçimleri, listeler, birleştirilmiş hücreli tablolar,
	gömülü görseller (`word/media/*`), sayfa yönü/kenar boşlukları ve üstbilgi/altbilgi (Header/Footer)
	ile birlikte tam sadakatli düzenlenebilir modele çevirir.
	"""
	import docx
	from docx.enum.section import WD_ORIENT
	from docx.table import Table
	from docx.text.paragraph import Paragraph

	d = docx.Document(file_path)
	landscape = False
	margin_preset = "normal"
	header_text = ""
	footer_text = ""

	if d.sections:
		sec = d.sections[0]
		landscape = (sec.orientation == WD_ORIENT.LANDSCAPE) or (
			sec.page_width is not None and sec.page_height is not None and sec.page_width > sec.page_height
		)
		try:
			lm_cm = float(sec.left_margin.cm) if sec.left_margin is not None else 2.5
			if lm_cm <= 1.6:
				margin_preset = "narrow"
			elif lm_cm >= 3.0:
				margin_preset = "wide"
		except Exception:
			margin_preset = "normal"

		try:
			if sec.header and not sec.header.is_linked_to_previous:
				header_text = "\n".join(p.text for p in sec.header.paragraphs if p.text.strip())
			elif sec.header:
				header_text = "\n".join(p.text for p in sec.header.paragraphs if p.text.strip())
		except Exception:
			header_text = ""
		try:
			if sec.footer:
				footer_text = "\n".join(p.text for p in sec.footer.paragraphs if p.text.strip())
		except Exception:
			footer_text = ""

	blocks_html: list[str] = []
	open_list_tag = ""

	def _close_open_list() -> None:
		nonlocal open_list_tag
		if open_list_tag:
			blocks_html.append(f"</{open_list_tag}>")
			open_list_tag = ""

	for child in d.element.body.iterchildren():
		if child.tag.endswith("}p"):
			p_obj = Paragraph(child, d)
			kind, h_str = _docx_paragraph_to_html(p_obj, d.part)
			if kind in ("ul", "ol"):
				if open_list_tag != kind:
					_close_open_list()
					open_list_tag = kind
					blocks_html.append(f"<{kind}>")
				blocks_html.append(h_str)
			else:
				_close_open_list()
				blocks_html.append(h_str)
		elif child.tag.endswith("}tbl"):
			_close_open_list()
			t_obj = Table(child, d)
			blocks_html.append(_docx_table_to_html(t_obj, d.part))

	_close_open_list()
	body_html = "\n".join(blocks_html).strip() or "<p><br/></p>"
	return {
		"filename": file_path.name,
		"html": body_html,
		"header_text": header_text,
		"footer_text": footer_text,
		"landscape": landscape,
		"margin_preset": margin_preset,
	}


class _DocxRichDOMNode:
	def __init__(self, tag: str, attrs: dict[str, str] | None = None) -> None:
		self.tag = tag
		self.attrs = attrs or {}
		self.children: list[_DocxRichDOMNode | str] = []


class _DocxRichHTMLTreeBuilder(_HTMLParser):
	_VOID_TAGS = frozenset({"br", "hr", "img", "input", "meta", "link"})

	def __init__(self) -> None:
		super().__init__(convert_charrefs=True)
		self.root = _DocxRichDOMNode("root")
		self._stack: list[_DocxRichDOMNode] = [self.root]

	def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
		t = tag.lower()
		node = _DocxRichDOMNode(t, {k.lower(): (v or "") for k, v in attrs})
		self._stack[-1].children.append(node)
		if t not in self._VOID_TAGS:
			self._stack.append(node)

	def handle_endtag(self, tag: str) -> None:
		t = tag.lower()
		for i in range(len(self._stack) - 1, 0, -1):
			if self._stack[i].tag == t:
				del self._stack[i:]
				break

	def handle_data(self, data: str) -> None:
		if data:
			self._stack[-1].children.append(data)


def _parse_inline_css_map(style_str: str) -> dict[str, str]:
	out: dict[str, str] = {}
	for part in str(style_str or "").split(";"):
		if ":" in part:
			k, v = part.split(":", 1)
			out[k.strip().lower()] = v.strip()
	return out


def _nearest_docx_highlight_enum(hex_col: str) -> Any:
	from docx.enum.text import WD_COLOR_INDEX

	h = hex_col.lstrip("#").upper()
	if len(h) != 6:
		return None
	r, g, b = int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
	# Beyaza çok yakınsa vurgulama yapma
	if r > 245 and g > 245 and b > 245:
		return None
	palette = [
		(WD_COLOR_INDEX.YELLOW, (254, 240, 138)),
		(WD_COLOR_INDEX.BRIGHT_GREEN, (187, 247, 208)),
		(WD_COLOR_INDEX.TURQUOISE, (165, 243, 252)),
		(WD_COLOR_INDEX.PINK, (245, 208, 254)),
		(WD_COLOR_INDEX.RED, (254, 202, 202)),
		(WD_COLOR_INDEX.GRAY_25, (226, 232, 240)),
	]
	best_enum = WD_COLOR_INDEX.YELLOW
	best_d = 10**9
	for en_val, (pr, pg, pb) in palette:
		d = (r - pr) ** 2 + (g - pg) ** 2 + (b - pb) ** 2
		if d < best_d:
			best_d = d
			best_enum = en_val
	return best_enum


def save_rich_html_to_docx(
	src_path: Path | None,
	dest_path: Path,
	doc_model: dict[str, Any],
) -> None:
	"""
	WYSIWYG Word Şerit Editöründen gelen zengin HTML ağacını run bazlı biçimleri (kalın, italik, altı çizili,
	üstü çizili, yazı tipi, punto, renk, vurgu), hizalamaları, madde işaretli/numaralı listeleri,
	birleştirilmiş hücreli tabloları, gömülü görselleri/PNG imzaları ve üstbilgi/altbilgiyi koruyarak
	gerçek `.docx` belgesine yazar.
	"""
	import docx
	from docx.enum.section import WD_ORIENT
	from docx.enum.text import WD_ALIGN_PARAGRAPH
	from docx.oxml import parse_xml
	from docx.oxml.ns import nsdecls
	from docx.shared import Cm, Inches, Pt, RGBColor

	if dest_path.exists():
		create_document_version_backup(dest_path, reason="save")

	d = docx.Document(src_path) if (src_path is not None and src_path.exists()) else docx.Document()

	# Mevcut gövde elemanlarını temizle (yalnızca sayfa ayarlarını tutan w:sectPr kalsın)
	body_el = d.element.body
	for child in list(body_el.iterchildren()):
		if not child.tag.endswith("}sectPr"):
			body_el.remove(child)

	# Sayfa yönü, kenar boşlukları ve Üstbilgi/Altbilgi ayarları
	if d.sections:
		sec = d.sections[0]
		want_land = bool(doc_model.get("landscape"))
		cur_w = sec.page_width or Cm(21.0)
		cur_h = sec.page_height or Cm(29.7)
		short_side = min(cur_w, cur_h)
		long_side = max(cur_w, cur_h)
		if want_land:
			sec.orientation = WD_ORIENT.LANDSCAPE
			sec.page_width = long_side
			sec.page_height = short_side
		else:
			sec.orientation = WD_ORIENT.PORTRAIT
			sec.page_width = short_side
			sec.page_height = long_side

		m_preset = str(doc_model.get("margin_preset") or "normal").lower()
		m_cm = 1.27 if m_preset == "narrow" else (3.17 if m_preset == "wide" else 2.5)
		sec.top_margin = Cm(m_cm)
		sec.bottom_margin = Cm(m_cm)
		sec.left_margin = Cm(m_cm)
		sec.right_margin = Cm(m_cm)

		if "header_text" in doc_model:
			hdr_txt = str(doc_model.get("header_text") or "").strip()
			try:
				hdr = sec.header
				hdr.is_linked_to_previous = False
				if hdr.paragraphs:
					hdr.paragraphs[0].text = hdr_txt
					for extra_hp in hdr.paragraphs[1:]:
						extra_hp.text = ""
				elif hdr_txt:
					hdr.add_paragraph(hdr_txt)
			except Exception:
				pass

		if "footer_text" in doc_model:
			ftr_txt = str(doc_model.get("footer_text") or "").strip()
			try:
				ftr = sec.footer
				ftr.is_linked_to_previous = False
				if ftr.paragraphs:
					ftr.paragraphs[0].text = ftr_txt
					for extra_fp in ftr.paragraphs[1:]:
						extra_fp.text = ""
				elif ftr_txt:
					ftr.add_paragraph(ftr_txt)
			except Exception:
				pass

	parser = _DocxRichHTMLTreeBuilder()
	parser.feed(str(doc_model.get("html") or "<p></p>"))

	def _safe_set_style(p_obj: Any, style_candidates: tuple[str, ...]) -> None:
		for st_nm in style_candidates:
			try:
				p_obj.style = st_nm
				return
			except Exception:
				continue

	def _apply_paragraph_css(p_obj: Any, css_map: dict[str, str]) -> None:
		al = css_map.get("text-align", "").lower()
		if al == "center":
			p_obj.alignment = WD_ALIGN_PARAGRAPH.CENTER
		elif al == "right":
			p_obj.alignment = WD_ALIGN_PARAGRAPH.RIGHT
		elif al == "justify":
			p_obj.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
		elif al == "left":
			p_obj.alignment = WD_ALIGN_PARAGRAPH.LEFT
		lh = css_map.get("line-height", "")
		if lh:
			try:
				lh_f = float(_re.sub(r"[^0-9.]", "", lh))
				if 0.8 <= lh_f <= 4.0:
					p_obj.paragraph_format.line_spacing = lh_f
			except Exception:
				pass

	def _emit_inline_children(p_obj: Any, node_or_list: list[Any], fmt_state: dict[str, Any]) -> None:
		for ch in node_or_list:
			if isinstance(ch, str):
				txt = ch.replace("\r", "")
				if not txt:
					continue
				r = p_obj.add_run(txt)
				if fmt_state.get("b"):
					r.bold = True
				if fmt_state.get("i"):
					r.italic = True
				if fmt_state.get("u"):
					r.underline = True
				if fmt_state.get("s"):
					r.font.strike = True
				if fmt_state.get("ff"):
					r.font.name = str(fmt_state["ff"]).split(",")[0].strip(" '\"")
				if fmt_state.get("fs_pt"):
					try:
						r.font.size = Pt(float(fmt_state["fs_pt"]))
					except Exception:
						pass
				if fmt_state.get("fg"):
					hex_c = _css_rgb_to_hex(fmt_state["fg"]).lstrip("#")
					if len(hex_c) == 6:
						r.font.color.rgb = RGBColor(int(hex_c[0:2], 16), int(hex_c[2:4], 16), int(hex_c[4:6], 16))
				if fmt_state.get("bg"):
					hl_en = _nearest_docx_highlight_enum(_css_rgb_to_hex(fmt_state["bg"]))
					if hl_en is not None:
						try:
							r.font.highlight_color = hl_en
						except Exception:
							pass
				continue

			t = ch.tag
			if t == "br":
				p_obj.add_run().add_break()
				continue
			if t == "hr" and (ch.attrs.get("data-page-break") == "1" or "rx-page-break" in ch.attrs.get("class", "")):
				d.add_page_break()
				continue
			if t == "img":
				src = ch.attrs.get("src", "")
				if src.startswith("data:image/") and ";base64," in src:
					try:
						b64_part = src.split(";base64,", 1)[1]
						img_bytes = _base64.b64decode(b64_part)
						css_i = _parse_inline_css_map(ch.attrs.get("style", ""))
						w_raw = css_i.get("width") or ch.attrs.get("width") or "180px"
						m_w = _re.search(r"(\d+(?:\.\d+)?)", w_raw)
						w_px = float(m_w.group(1)) if m_w else 180.0
						w_in = max(0.4, min(6.6, w_px / 96.0))
						p_obj.add_run().add_picture(_io_mod.BytesIO(img_bytes), width=Inches(round(w_in, 2)))
					except Exception:
						pass
				continue

			next_fmt = dict(fmt_state)
			if t in ("b", "strong"):
				next_fmt["b"] = True
			elif t in ("i", "em"):
				next_fmt["i"] = True
			elif t in ("u", "ins"):
				next_fmt["u"] = True
			elif t in ("s", "strike", "del"):
				next_fmt["s"] = True

			if ch.attrs.get("color"):
				next_fmt["fg"] = ch.attrs["color"]
			if ch.attrs.get("face"):
				next_fmt["ff"] = ch.attrs["face"]

			css_m = _parse_inline_css_map(ch.attrs.get("style", ""))
			if "font-weight" in css_m:
				fw = css_m["font-weight"].lower()
				if fw in ("bold", "700", "800", "900"):
					next_fmt["b"] = True
			if css_m.get("font-style") == "italic":
				next_fmt["i"] = True
			td_val = css_m.get("text-decoration", "") + " " + css_m.get("text-decoration-line", "")
			if "underline" in td_val:
				next_fmt["u"] = True
			if "line-through" in td_val:
				next_fmt["s"] = True
			if "font-family" in css_m:
				next_fmt["ff"] = css_m["font-family"]
			if "font-size" in css_m:
				fs_s = css_m["font-size"].lower()
				m_fs = _re.search(r"(\d+(?:\.\d+)?)", fs_s)
				if m_fs:
					num_fs = float(m_fs.group(1))
					next_fmt["fs_pt"] = round(num_fs * 0.75, 1) if "px" in fs_s else num_fs
			if "color" in css_m:
				next_fmt["fg"] = css_m["color"]
			if "background-color" in css_m:
				next_fmt["bg"] = css_m["background-color"]

			_emit_inline_children(p_obj, ch.children, next_fmt)

	def _emit_table_node(container: Any, tbl_node: _DocxRichDOMNode) -> None:
		tr_nodes: list[_DocxRichDOMNode] = []
		for sub in tbl_node.children:
			if isinstance(sub, _DocxRichDOMNode):
				if sub.tag == "tr":
					tr_nodes.append(sub)
				elif sub.tag in ("thead", "tbody", "tfoot"):
					tr_nodes.extend(x for x in sub.children if isinstance(x, _DocxRichDOMNode) and x.tag == "tr")
		if not tr_nodes:
			return

		# Gerçek sütun sayısını colspan/rowspan hesaba katarak bul
		occupied: dict[tuple[int, int], bool] = {}
		placed_cells: list[tuple[int, int, int, int, _DocxRichDOMNode]] = []
		max_cols = 1
		for r_idx, tr in enumerate(tr_nodes):
			c_cursor = 0
			for td in tr.children:
				if not isinstance(td, _DocxRichDOMNode) or td.tag not in ("td", "th"):
					continue
				while occupied.get((r_idx, c_cursor)):
					c_cursor += 1
				cs = max(1, int(td.attrs.get("colspan") or 1)) if str(td.attrs.get("colspan") or "1").isdigit() else 1
				rs = max(1, int(td.attrs.get("rowspan") or 1)) if str(td.attrs.get("rowspan") or "1").isdigit() else 1
				for dr in range(rs):
					for dc in range(cs):
						occupied[(r_idx + dr, c_cursor + dc)] = True
				placed_cells.append((r_idx, c_cursor, rs, cs, td))
				max_cols = max(max_cols, c_cursor + cs)
				c_cursor += cs

		n_rows = max(len(tr_nodes), max((r + rs for r, _, rs, _, _ in placed_cells), default=1))
		dx_tbl = container.add_table(rows=n_rows, cols=max_cols)
		try:
			dx_tbl.style = "Table Grid"
		except Exception:
			pass

		for r_idx, c_idx, rs, cs, td in placed_cells:
			anchor_cell = dx_tbl.cell(r_idx, c_idx)
			if rs > 1 or cs > 1:
				end_cell = dx_tbl.cell(min(n_rows - 1, r_idx + rs - 1), min(max_cols - 1, c_idx + cs - 1))
				try:
					anchor_cell.merge(end_cell)
				except Exception:
					pass

			css_td = _parse_inline_css_map(td.attrs.get("style", ""))
			bg_hex = _css_rgb_to_hex(css_td.get("background-color") or css_td.get("background") or "").lstrip("#")
			if not bg_hex and td.tag == "th":
				bg_hex = "F1F5F9"
			if len(bg_hex) == 6 and bg_hex != "FFFFFF":
				try:
					shd = parse_xml(f'<w:shd {nsdecls("w")} w:fill="{bg_hex}"/>')
					anchor_cell._tc.get_or_add_tcPr().append(shd)
				except Exception:
					pass

			# Hücre içi blok veya satır içi düğümleri yaz
			block_kids = [k for k in td.children if isinstance(k, _DocxRichDOMNode) and k.tag in ("p", "div", "h1", "h2", "h3", "ul", "ol")]
			base_fmt = {"b": True} if td.tag == "th" else {}
			if block_kids:
				first_p_used = False
				for bk in td.children:
					if isinstance(bk, str) and not bk.strip():
						continue
					if isinstance(bk, _DocxRichDOMNode) and bk.tag in ("p", "div", "h1", "h2", "h3"):
						cp = anchor_cell.paragraphs[0] if not first_p_used else anchor_cell.add_paragraph()
						first_p_used = True
						_apply_paragraph_css(cp, _parse_inline_css_map(bk.attrs.get("style", "")))
						_emit_inline_children(cp, bk.children, dict(base_fmt))
					else:
						cp = anchor_cell.paragraphs[0] if not first_p_used else anchor_cell.add_paragraph()
						first_p_used = True
						_emit_inline_children(cp, [bk], dict(base_fmt))
			else:
				cp = anchor_cell.paragraphs[0]
				_apply_paragraph_css(cp, css_td)
				_emit_inline_children(cp, td.children, dict(base_fmt))

	def _emit_blocks(container: Any, nodes: list[Any]) -> None:
		for nd in nodes:
			if isinstance(nd, str):
				if nd.strip():
					p = container.add_paragraph()
					_emit_inline_children(p, [nd], {})
				continue

			t = nd.tag
			if t in ("h1", "h2", "h3"):
				lvl = int(t[1])
				p = container.add_heading(level=lvl)
				_apply_paragraph_css(p, _parse_inline_css_map(nd.attrs.get("style", "")))
				_emit_inline_children(p, nd.children, {})
			elif t == "blockquote":
				p = container.add_paragraph()
				_safe_set_style(p, ("Quote", "Intense Quote", "Normal"))
				_apply_paragraph_css(p, _parse_inline_css_map(nd.attrs.get("style", "")))
				_emit_inline_children(p, nd.children, {"i": True})
			elif t in ("ul", "ol"):
				is_num = (t == "ol")
				for idx_li, li in enumerate([x for x in nd.children if isinstance(x, _DocxRichDOMNode) and x.tag == "li"], start=1):
					p = container.add_paragraph()
					style_applied = False
					for cand in (("List Number",) if is_num else ("List Bullet",)):
						try:
							p.style = cand
							style_applied = True
							break
						except Exception:
							pass
					if not style_applied:
						p.add_run(f"{idx_li}. " if is_num else "• ")
					_apply_paragraph_css(p, _parse_inline_css_map(li.attrs.get("style", "")))
					_emit_inline_children(p, li.children, {})
			elif t == "table":
				_emit_table_node(container, nd)
			elif t == "hr":
				d.add_page_break()
			elif t in ("p", "div", "section", "article"):
				# İçinde alt tablo veya çoklu blok varsa özyinelemeli aç
				has_sub_blocks = any(
					isinstance(k, _DocxRichDOMNode) and k.tag in ("p", "div", "h1", "h2", "h3", "ul", "ol", "table", "blockquote")
					for k in nd.children
				)
				if t == "div" and has_sub_blocks:
					_emit_blocks(container, nd.children)
				else:
					p = container.add_paragraph()
					_apply_paragraph_css(p, _parse_inline_css_map(nd.attrs.get("style", "")))
					_emit_inline_children(p, nd.children, {})
			else:
				p = container.add_paragraph()
				_emit_inline_children(p, [nd], {})

	_emit_blocks(d, parser.root.children)
	d.save(dest_path)


def build_docx_ribbon_editor_widget(
	*,
	widget_id: str,
	stage_marker_id: str,
	sync_key: str,
	doc_model: dict[str, Any],
	default_copy_stem: str,
	placeholders_map: dict[str, str],
	saved_signatures: list[dict[str, Any]],
) -> tuple[str, str]:
	"""
	Microsoft Word benzeri Giriş / Ekle / Sayfa Düzeni Şerit Menülü (Ribbon), gerçek A4 kâğıt
	boyutlarında (çok sayfalı kılavuz çizgili), üstbilgi/altbilgi, tablo yönetimi, boyutlandırılabilir
	resim ve PNG imza destekli %100 çevrimdışı WYSIWYG Word editörü üretir.
	"""
	esc_id = html.escape(widget_id, quote=True)
	esc_stage = html.escape(stage_marker_id, quote=True)
	esc_sync = html.escape(sync_key, quote=True)
	esc_stem = html.escape(default_copy_stem, quote=True)

	sigs_payload = [
		{
			"name": str(s.get("name") or "İmza"),
			"b64": _base64.b64encode(s["bytes"]).decode("ascii"),
		}
		for s in (saved_signatures or [])[:15]
		if s.get("bytes")
	]

	sig_options_html = "".join(
		f'<option value="{idx}">🖋️ {html.escape(s["name"])}</option>'
		for idx, s in enumerate(sigs_payload)
	)
	sig_select_html = (
		f'<select class="rx-wd-sel" data-sig-pick style="max-width:140px;" title="Kayıtlı Kurum PNG İmzası">'
		f'<option value="">🖋️ PNG İmza Ekle...</option>{sig_options_html}</select>'
		if sigs_payload
		else ""
	)

	is_land = bool(doc_model.get("landscape"))
	m_preset = str(doc_model.get("margin_preset") or "normal")
	hdr_val = html.escape(str(doc_model.get("header_text") or ""), quote=True)
	ftr_val = html.escape(str(doc_model.get("footer_text") or ""), quote=True)

	markup = f"""
<style>
.revir-field:has(input[data-key="{esc_sync}"]) {{ display: none !important; }}
.rx-wd-shell {{
	border: 1px solid var(--line, #cbd5e1);
	border-radius: 10px;
	background: #e2e8f0;
	box-shadow: 0 6px 20px rgba(15,23,42,0.08);
	overflow: hidden;
	display: flex;
	flex-direction: column;
}}
.rx-wd-ribbon {{
	background: linear-gradient(180deg, #f8fafc 0%, #eff6ff 100%);
	border-bottom: 1px solid #cbd5e1;
	padding: 6px 10px;
	display: flex;
	flex-wrap: wrap;
	align-items: center;
	gap: 5px;
}}
.rx-wd-grp {{
	display: inline-flex; align-items: center; gap: 3px;
	padding-right: 7px; margin-right: 3px; border-right: 1px solid #cbd5e1;
}}
.rx-wd-grp:last-child {{ border-right: none; }}
.rx-wd-btn {{
	height: 28px; min-width: 28px; padding: 0 7px;
	border: 1px solid transparent; border-radius: 5px;
	background: transparent; color: #1e293b;
	font-size: 12px; font-weight: 600; cursor: pointer;
	display: inline-flex; align-items: center; justify-content: center; gap: 3px;
}}
.rx-wd-btn:hover {{ background: #dbeafe; border-color: #93c5fd; }}
.rx-wd-btn.primary {{ background: #1d4ed8; color: #ffffff; border-color: #1e40af; font-weight: 700; padding: 0 11px; }}
.rx-wd-btn.primary:hover {{ background: #1e40af; }}
.rx-wd-btn.sec {{ background: #ffffff; border-color: #cbd5e1; color: #0f172a; padding: 0 8px; }}
.rx-wd-btn.sec:hover {{ background: #f1f5f9; }}
.rx-wd-sel {{
	height: 28px; border: 1px solid #cbd5e1; border-radius: 5px;
	background: #ffffff; color: #0f172a; font-size: 12px; padding: 0 6px;
}}
.rx-wd-color {{
	width: 24px; height: 24px; padding: 1px; border: 1px solid #cbd5e1;
	border-radius: 4px; background: #ffffff; cursor: pointer;
}}
.rx-wd-subbar {{
	background: #f8fafc;
	border-bottom: 1px solid #cbd5e1;
	padding: 5px 10px;
	display: flex; flex-wrap: wrap; align-items: center; justify-content: space-between; gap: 6px;
}}
.rx-wd-desk {{
	height: 580px;
	overflow: auto;
	padding: 22px 16px 36px 16px;
	background: #cbd5e1;
	display: flex;
	flex-direction: column;
	align-items: center;
}}
.rx-wd-paper {{
	width: 794px;
	min-height: 1123px;
	background-color: #ffffff;
	background-image: repeating-linear-gradient(
		to bottom,
		transparent 0px,
		transparent 1121px,
		#94a3b8 1121px,
		#e2e8f0 1123px
	);
	color: #0f172a;
	box-shadow: 0 12px 32px rgba(15,23,42,0.22);
	border: 1px solid #94a3b8;
	border-radius: 2px;
	display: flex;
	flex-direction: column;
	transform-origin: top center;
	transition: width 0.15s ease, padding 0.15s ease;
}}
.rx-wd-paper.is-landscape {{
	width: 1123px;
	min-height: 794px;
	background-image: repeating-linear-gradient(
		to bottom,
		transparent 0px,
		transparent 792px,
		#94a3b8 792px,
		#e2e8f0 794px
	);
}}
.rx-wd-hf {{
	padding: 8px 56px;
	border-bottom: 1px dashed #cbd5e1;
	background: rgba(248,250,252,0.75);
	display: flex; align-items: center; gap: 8px;
}}
.rx-wd-hf.is-footer {{
	border-bottom: none;
	border-top: 1px dashed #cbd5e1;
	margin-top: auto;
}}
.rx-wd-hf input {{
	flex: 1; border: none; background: transparent; font-size: 10pt;
	color: #475569; outline: none;
}}
.rx-wd-hf input:focus {{ color: #0f172a; background: #ffffff; box-shadow: 0 1px 0 #2563eb; }}
.rx-wd-editor {{
	flex: 1;
	padding: 46px 72px;
	outline: none;
	font-family: Calibri, "Segoe UI", Arial, sans-serif;
	font-size: 11pt;
	line-height: 1.45;
	color: #0f172a;
	word-break: break-word;
}}
.rx-wd-paper.m-narrow .rx-wd-editor, .rx-wd-paper.m-narrow .rx-wd-hf {{ padding-left: 36px; padding-right: 36px; }}
.rx-wd-paper.m-wide .rx-wd-editor, .rx-wd-paper.m-wide .rx-wd-hf {{ padding-left: 104px; padding-right: 104px; }}
.rx-wd-editor h1 {{ font-size: 17pt; color: #0f172a; margin: 0 0 10px 0; border-bottom: 1.5px solid #0f766e; padding-bottom: 4px; }}
.rx-wd-editor h2 {{ font-size: 14pt; color: #0f766e; margin: 12px 0 6px 0; }}
.rx-wd-editor h3 {{ font-size: 12pt; color: #1e293b; margin: 10px 0 4px 0; }}
.rx-wd-editor p {{ margin: 0 0 8px 0; }}
.rx-wd-editor blockquote {{ border-left: 3px solid #2563eb; padding-left: 12px; color: #334155; font-style: italic; margin: 8px 0; }}
.rx-wd-editor table {{ width: 100%; border-collapse: collapse; margin: 10px 0; }}
.rx-wd-editor th, .rx-wd-editor td {{ border: 1px solid #94a3b8; padding: 5px 8px; vertical-align: top; min-width: 36px; }}
.rx-wd-editor img.rx-sel-img {{ outline: 2.5px solid #2563eb; cursor: ew-resize; }}
.rx-wd-editor hr.rx-page-break {{
	border: none; border-top: 2px dashed #2563eb; margin: 18px 0; position: relative;
}}
.rx-wd-status {{
	background: #1e3a8a; color: #ffffff; font-size: 11.5px; font-weight: 600;
	padding: 5px 12px; display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px;
}}
</style>

<div id="{esc_id}" class="rx-wd-shell" data-sync-key="{esc_sync}">
	<div id="{esc_stage}" style="display:none;"></div>
	<div class="rx-wd-ribbon">
		<div class="rx-wd-grp">
			<button type="button" class="rx-wd-btn primary" data-act="save_over" data-office-shortcut-save="1" title="Biçimleri, tabloları ve görselleri koruyarak Word (.docx) üzerine kaydet (Ctrl+S)">💾 Kaydet</button>
			<input type="text" class="rx-wd-sel" data-copy-stem value="{esc_stem}" style="width:136px;" title="Farklı Kaydet / PDF Dosya Adı"/>
			<button type="button" class="rx-wd-btn sec" data-act="save_copy" title="Yeni Word (.docx) kopyası olarak kaydet">📘 Farklı Kaydet</button>
			<button type="button" class="rx-wd-btn sec" data-act="save_pdf" title="Yüksek kaliteli vektör A4 PDF olarak Evrak Deposuna kaydet">📑 A4 PDF</button>
		</div>
		<div class="rx-wd-grp">
			<button type="button" class="rx-wd-btn" data-cmd="undo" title="Geri Al (Ctrl+Z)">↩</button>
			<button type="button" class="rx-wd-btn" data-cmd="redo" title="Yinele (Ctrl+Y)">↪</button>
		</div>
		<div class="rx-wd-grp">
			<select class="rx-wd-sel" data-block-tag title="Paragraf Stili">
				<option value="P">Normal Metin</option>
				<option value="H1">Başlık 1</option>
				<option value="H2">Başlık 2</option>
				<option value="H3">Başlık 3</option>
				<option value="BLOCKQUOTE">Alıntı</option>
			</select>
			<select class="rx-wd-sel" data-font-name title="Yazı Tipi">
				<option value="Calibri">Calibri</option>
				<option value="Arial">Arial</option>
				<option value="Times New Roman">Times New Roman</option>
				<option value="Verdana">Verdana</option>
				<option value="Courier New">Courier New</option>
			</select>
			<select class="rx-wd-sel" data-font-pt title="Punto">
				<option value="9">9</option>
				<option value="10">10</option>
				<option value="11" selected>11</option>
				<option value="12">12</option>
				<option value="14">14</option>
				<option value="16">16</option>
				<option value="18">18</option>
				<option value="22">22</option>
				<option value="28">28</option>
			</select>
		</div>
		<div class="rx-wd-grp">
			<button type="button" class="rx-wd-btn" data-cmd="bold" title="Kalın (Ctrl+B)"><b>K</b></button>
			<button type="button" class="rx-wd-btn" data-cmd="italic" title="İtalik (Ctrl+I)"><i>T</i></button>
			<button type="button" class="rx-wd-btn" data-cmd="underline" title="Altı Çizili (Ctrl+U)"><u>A</u></button>
			<button type="button" class="rx-wd-btn" data-cmd="strikeThrough" title="Üstü Çizili"><s>Ü</s></button>
			<label style="font-size:11px;font-weight:700;display:inline-flex;align-items:center;gap:2px;" title="Yazı Rengi">
				A<input type="color" class="rx-wd-color" data-fore-color value="#0f172a"/>
			</label>
			<label style="font-size:11px;font-weight:700;display:inline-flex;align-items:center;gap:2px;" title="Vurgulama Rengi">
				🖍️<input type="color" class="rx-wd-color" data-hilite-color value="#fef08a"/>
			</label>
			<button type="button" class="rx-wd-btn" data-cmd="removeFormat" title="Biçimlendirmeyi Temizle">🧹</button>
		</div>
		<div class="rx-wd-grp">
			<button type="button" class="rx-wd-btn" data-cmd="justifyLeft" title="Sola Hizala">⬅</button>
			<button type="button" class="rx-wd-btn" data-cmd="justifyCenter" title="Ortala">⬌</button>
			<button type="button" class="rx-wd-btn" data-cmd="justifyRight" title="Sağa Hizala">➡</button>
			<button type="button" class="rx-wd-btn" data-cmd="justifyFull" title="İki Yana Yasla">☰</button>
			<button type="button" class="rx-wd-btn" data-cmd="insertUnorderedList" title="Madde İşaretli Liste">• Liste</button>
			<button type="button" class="rx-wd-btn" data-cmd="insertOrderedList" title="Numaralı Liste">1. Liste</button>
			<select class="rx-wd-sel" data-line-height title="Satır Aralığı">
				<option value="">↕ Satır...</option>
				<option value="1.15">1.15</option>
				<option value="1.5">1.5</option>
				<option value="2.0">2.0</option>
			</select>
		</div>
	</div>

	<div class="rx-wd-subbar">
		<div style="display:flex;flex-wrap:wrap;align-items:center;gap:4px;">
			<button type="button" class="rx-wd-btn sec" data-act="ins_table" title="İmleç konumuna yeni tablo ekle">⊞ Tablo Ekle</button>
			<button type="button" class="rx-wd-btn sec" data-act="tbl_add_row" title="Seçili tabloya satır ekle">+Satır</button>
			<button type="button" class="rx-wd-btn sec" data-act="tbl_del_row" title="Seçili tablodan satır sil">-Satır</button>
			<button type="button" class="rx-wd-btn sec" data-act="tbl_add_col" title="Seçili tabloya sütun ekle">+Sütun</button>
			<button type="button" class="rx-wd-btn sec" data-act="tbl_del_col" title="Seçili tablodan sütun sil">-Sütun</button>
			<button type="button" class="rx-wd-btn sec" data-act="ins_img_btn" title="Bilgisayardan görsel/logo ekle">🖼️ Görsel Ekle</button>
			<input type="file" accept="image/*" data-img-file style="display:none;"/>
			{sig_select_html}
			<button type="button" class="rx-wd-btn sec" data-act="img_smaller" title="Seçili Görseli/İmzayı Küçült">🔍-</button>
			<button type="button" class="rx-wd-btn sec" data-act="img_larger" title="Seçili Görseli/İmzayı Büyüt">🔍+</button>
			<button type="button" class="rx-wd-btn sec" data-act="ins_page_break" title="Sayfa Sonu Ekle">✂ Sayfa Sonu</button>
			<select class="rx-wd-sel" data-placeholder-pick title="Okul ve Aktif Öğrenci Bilgisi Ekle">
				<option value="">⚡ Okul/Öğrenci Alanı Ekle...</option>
				<option value="[OKUL_ADI]">🏫 Okul Adı</option>
				<option value="[TARİH]">📅 Bugünün Tarihi</option>
				<option value="[HEMŞİRE_ADI]">🩺 Hemşire / Görevli Adı</option>
				<option value="[MÜDÜR_ADI]">👔 Okul Müdürü Adı</option>
				<option value="[ÖĞRENCİ_ADI]">👤 Aktif Öğrenci Adı</option>
				<option value="[SINIF]">🏷️ Aktif Öğrenci Sınıfı</option>
				<option value="[OKUL_NO]">🔢 Aktif Öğrenci Okul No</option>
			</select>
			<button type="button" class="rx-wd-btn sec" data-act="fill_all_placeholders" title="Belgedeki tüm [OKUL_ADI], [TARİH], [ÖĞRENCİ_ADI] yer tutucularını otomatik doldur">⚡ Tümünü Doldur</button>
		</div>
		<div style="display:flex;flex-wrap:wrap;align-items:center;gap:4px;">
			<select class="rx-wd-sel" data-page-orient title="A4 Sayfa Yönü">
				<option value="portrait" {"selected" if not is_land else ""}>📄 A4 Dikey</option>
				<option value="landscape" {"selected" if is_land else ""}>📐 A4 Yatay</option>
			</select>
			<select class="rx-wd-sel" data-page-margin title="Kenar Boşlukları">
				<option value="normal" {"selected" if m_preset == "normal" else ""}>Kenar: Normal (2.5 cm)</option>
				<option value="narrow" {"selected" if m_preset == "narrow" else ""}>Kenar: Dar (1.27 cm)</option>
				<option value="wide" {"selected" if m_preset == "wide" else ""}>Kenar: Geniş (3.17 cm)</option>
			</select>
			<select class="rx-wd-sel" data-page-zoom title="Yakınlaştırma">
				<option value="0.85">%85</option>
				<option value="1" selected>%100</option>
				<option value="1.15">%115</option>
				<option value="1.3">%130</option>
			</select>
			<input type="text" class="rx-wd-sel" data-wd-find data-office-shortcut-find="1" placeholder="🔍 Bul..." style="width:94px;"/>
			<input type="text" class="rx-wd-sel" data-wd-rep placeholder="Değiştir..." style="width:94px;"/>
			<button type="button" class="rx-wd-btn sec" data-act="replace_all" title="Belgede Bul ve Tümünü Değiştir">🔄</button>
		</div>
	</div>

	<div class="rx-wd-desk">
		<div class="rx-wd-paper{" is-landscape" if is_land else ""} m-{html.escape(m_preset)}" data-paper>
			<div class="rx-wd-hf">
				<span style="font-size:10px;font-weight:700;color:#94a3b8;">ÜSTBİLGİ:</span>
				<input type="text" data-header-inp value="{hdr_val}" placeholder="Üstbilgi eklemek için tıklayın (örn. T.C. Millî Eğitim Bakanlığı — Okul Revir Birimi)..."/>
			</div>
			<div class="rx-wd-editor" contenteditable="true" spellcheck="true" data-editor>{doc_model.get("html") or "<p><br/></p>"}</div>
			<div class="rx-wd-hf is-footer">
				<span style="font-size:10px;font-weight:700;color:#94a3b8;">ALTBİLGİ:</span>
				<input type="text" data-footer-inp value="{ftr_val}" placeholder="Altbilgi eklemek için tıklayın..."/>
			</div>
		</div>
	</div>

	<div class="rx-wd-status">
		<span data-wd-page-info>📄 Tahmini Sayfa: 1 · Kelime: 0</span>
		<span>💡 Görsele/imzaya tıklayıp 🔍- / 🔍+ ile boyutlandırabilir, tablo hücresine tıklayıp +Satır/+Sütun ekleyebilirsiniz.</span>
	</div>
</div>
"""

	js_cfg = json.dumps(
		{
			"widgetId": widget_id,
			"placeholders": placeholders_map,
			"signatures": sigs_payload,
		},
		ensure_ascii=False,
	).replace("</", "<\\/")

	script = f"""<script>
(function() {{
	var cfg = {js_cfg};
	var root = document.getElementById(cfg.widgetId);
	if (!root || root.dataset.wdBound === "1") return;
	root.dataset.wdBound = "1";

	var syncKey = root.dataset.syncKey;
	var editor = root.querySelector("[data-editor]");
	var paper = root.querySelector("[data-paper]");
	var hdrInp = root.querySelector("[data-header-inp]");
	var ftrInp = root.querySelector("[data-footer-inp]");
	var copyStemInp = root.querySelector("[data-copy-stem]");
	var pageInfo = root.querySelector("[data-wd-page-info]");
	var activeImg = null;
	var savedRange = null;

	function saveSelection() {{
		var sel = window.getSelection();
		if (sel && sel.rangeCount > 0 && editor.contains(sel.anchorNode)) {{
			savedRange = sel.getRangeAt(0).cloneRange();
		}}
	}}

	function restoreSelection() {{
		editor.focus();
		if (savedRange) {{
			var sel = window.getSelection();
			sel.removeAllRanges();
			sel.addRange(savedRange);
		}}
	}}

	editor.addEventListener("keyup", function() {{ saveSelection(); updateStatus(); }});
	editor.addEventListener("mouseup", function() {{ saveSelection(); }});
	editor.addEventListener("input", function() {{ updateStatus(); }});

	editor.addEventListener("click", function(ev) {{
		if (activeImg) activeImg.classList.remove("rx-sel-img");
		if (ev.target && ev.target.tagName === "IMG") {{
			activeImg = ev.target;
			activeImg.classList.add("rx-sel-img");
		}} else {{
			activeImg = null;
		}}
	}});

	function updateStatus() {{
		var txt = (editor.innerText || "").trim();
		var words = txt ? txt.split(/\\s+/).length : 0;
		var isLand = paper.classList.contains("is-landscape");
		var unitH = isLand ? 794 : 1123;
		var pages = Math.max(1, Math.ceil(paper.offsetHeight / unitH));
		pageInfo.textContent = "📄 Sayfa: " + pages + " (A4 " + (isLand ? "Yatay" : "Dikey") + ") · Kelime: " + words + " · Karakter: " + txt.length;
	}}

	function insertHtmlAtCursor(htmlSnippet) {{
		restoreSelection();
		document.execCommand("insertHTML", false, htmlSnippet);
		saveSelection();
		updateStatus();
	}}

	function findActiveTableCell() {{
		restoreSelection();
		var sel = window.getSelection();
		var nd = sel && sel.anchorNode ? (sel.anchorNode.nodeType === 3 ? sel.anchorNode.parentNode : sel.anchorNode) : null;
		return (nd && nd.closest) ? nd.closest("td, th") : null;
	}}

	root.addEventListener("click", function(ev) {{
		var cmdBtn = ev.target.closest ? ev.target.closest("[data-cmd]") : null;
		if (cmdBtn) {{
			ev.preventDefault();
			restoreSelection();
			document.execCommand(cmdBtn.dataset.cmd, false, null);
			saveSelection();
			updateStatus();
			return;
		}}
		var actBtn = ev.target.closest ? ev.target.closest("[data-act]") : null;
		if (!actBtn) return;
		var act = actBtn.dataset.act;

		if (act === "ins_table") {{
			var rc = window.prompt("Tablo boyutu (SatırxSütun):", "3x3");
			if (!rc) return;
			var m = /(\\d+)\\s*[xX*\\s]\\s*(\\d+)/.exec(rc);
			var nr = m ? Math.max(1, Math.min(30, parseInt(m[1], 10))) : 3;
			var nc = m ? Math.max(1, Math.min(12, parseInt(m[2], 10))) : 3;
			var tbl = '<table class="rx-docx-tbl" style="width:100%;border-collapse:collapse;margin:10px 0;"><tbody>';
			for (var r = 0; r < nr; r++) {{
				tbl += "<tr>";
				for (var c = 0; c < nc; c++) {{
					if (r === 0) tbl += '<th style="border:1px solid #94a3b8;padding:5px 8px;background-color:#f1f5f9;">Başlık ' + (c + 1) + "</th>";
					else tbl += '<td style="border:1px solid #94a3b8;padding:5px 8px;">&nbsp;</td>';
				}}
				tbl += "</tr>";
			}}
			tbl += "</tbody></table><p><br/></p>";
			insertHtmlAtCursor(tbl);
		}} else if (act === "tbl_add_row") {{
			var td = findActiveTableCell();
			if (!td) {{ window.alert("Lütfen önce tablo içinde bir hücreye tıklayın."); return; }}
			var tr = td.parentNode;
			var newTr = tr.cloneNode(true);
			newTr.querySelectorAll("td, th").forEach(function(c) {{ c.innerHTML = "&nbsp;"; }});
			tr.parentNode.insertBefore(newTr, tr.nextSibling);
		}} else if (act === "tbl_del_row") {{
			var td2 = findActiveTableCell();
			if (!td2) return;
			var tr2 = td2.parentNode, tb2 = tr2.parentNode;
			if (tb2.querySelectorAll("tr").length <= 1) tb2.closest("table").remove();
			else tr2.remove();
		}} else if (act === "tbl_add_col") {{
			var td3 = findActiveTableCell();
			if (!td3) {{ window.alert("Lütfen önce tablo içinde bir hücreye tıklayın."); return; }}
			var colIdx = Array.prototype.indexOf.call(td3.parentNode.children, td3);
			td3.closest("table").querySelectorAll("tr").forEach(function(row, rIdx) {{
				var cell = document.createElement(rIdx === 0 && row.querySelector("th") ? "th" : "td");
				cell.style.cssText = "border:1px solid #94a3b8;padding:5px 8px;" + (cell.tagName === "TH" ? "background-color:#f1f5f9;" : "");
				cell.innerHTML = "&nbsp;";
				var ref = row.children[colIdx + 1] || null;
				row.insertBefore(cell, ref);
			}});
		}} else if (act === "tbl_del_col") {{
			var td4 = findActiveTableCell();
			if (!td4) return;
			var cIdx = Array.prototype.indexOf.call(td4.parentNode.children, td4);
			var tbl4 = td4.closest("table");
			tbl4.querySelectorAll("tr").forEach(function(row) {{
				if (row.children.length > 1 && row.children[cIdx]) row.children[cIdx].remove();
			}});
		}} else if (act === "ins_img_btn") {{
			root.querySelector("[data-img-file]").click();
		}} else if (act === "img_smaller" || act === "img_larger") {{
			if (!activeImg) {{ window.alert("Boyutlandırmak için önce belgedeki bir görsele veya PNG imzaya tıklayın."); return; }}
			var curW = activeImg.getBoundingClientRect().width || 180;
			var nextW = Math.max(40, Math.min(680, Math.round(curW * (act === "img_larger" ? 1.2 : 0.82))));
			activeImg.style.width = nextW + "px";
		}} else if (act === "ins_page_break") {{
			insertHtmlAtCursor('<hr class="rx-page-break" data-page-break="1" contenteditable="false"/><p><br/></p>');
		}} else if (act === "fill_all_placeholders") {{
			var h = editor.innerHTML;
			Object.keys(cfg.placeholders || {{}}).forEach(function(phKey) {{
				var val = cfg.placeholders[phKey];
				if (val) h = h.split(phKey).join(val);
			}});
			editor.innerHTML = h;
			updateStatus();
		}} else if (act === "replace_all") {{
			var fTxt = root.querySelector("[data-wd-find]").value;
			var rTxt = root.querySelector("[data-wd-rep]").value;
			if (!fTxt) return;
			var walker = document.createTreeWalker(editor, NodeFilter.SHOW_TEXT, null);
			var nodes = [];
			while (walker.nextNode()) nodes.push(walker.currentNode);
			nodes.forEach(function(tn) {{
				if (tn.nodeValue && tn.nodeValue.indexOf(fTxt) >= 0) {{
					tn.nodeValue = tn.nodeValue.split(fTxt).join(rTxt);
				}}
			}});
			updateStatus();
		}} else if (act === "save_over" || act === "save_copy" || act === "save_pdf") {{
			if (activeImg) activeImg.classList.remove("rx-sel-img");
			if (window.__revirFieldChange && syncKey) {{
				window.__revirFieldChange(syncKey, JSON.stringify({{
					op: act,
					copy_stem: copyStemInp ? copyStemInp.value : "",
					doc_model: {{
						html: editor.innerHTML,
						header_text: hdrInp ? hdrInp.value : "",
						footer_text: ftrInp ? ftrInp.value : "",
						landscape: paper.classList.contains("is-landscape"),
						margin_preset: root.querySelector("[data-page-margin]").value
					}}
				}}));
			}}
		}}
	}});

	root.querySelector("[data-block-tag]").addEventListener("change", function(ev) {{
		restoreSelection();
		document.execCommand("formatBlock", false, "<" + ev.target.value + ">");
	}});
	root.querySelector("[data-font-name]").addEventListener("change", function(ev) {{
		restoreSelection();
		document.execCommand("fontName", false, ev.target.value);
	}});
	root.querySelector("[data-font-pt]").addEventListener("change", function(ev) {{
		var pt = ev.target.value;
		restoreSelection();
		var sel = window.getSelection();
		if (sel && !sel.isCollapsed) {{
			document.execCommand("fontSize", false, "7");
			editor.querySelectorAll('font[size="7"]').forEach(function(fEl) {{
				var sp = document.createElement("span");
				sp.style.fontSize = pt + "pt";
				sp.innerHTML = fEl.innerHTML;
				fEl.parentNode.replaceChild(sp, fEl);
			}});
		}}
	}});
	root.querySelector("[data-fore-color]").addEventListener("input", function(ev) {{
		restoreSelection();
		document.execCommand("foreColor", false, ev.target.value);
	}});
	root.querySelector("[data-hilite-color]").addEventListener("input", function(ev) {{
		restoreSelection();
		document.execCommand("hiliteColor", false, ev.target.value);
	}});
	root.querySelector("[data-line-height]").addEventListener("change", function(ev) {{
		var v = ev.target.value;
		if (!v) return;
		restoreSelection();
		var sel = window.getSelection();
		var nd = sel && sel.anchorNode ? (sel.anchorNode.nodeType === 3 ? sel.anchorNode.parentNode : sel.anchorNode) : null;
		var blk = nd && nd.closest ? nd.closest("p, h1, h2, h3, li, blockquote") : null;
		if (blk && editor.contains(blk)) blk.style.lineHeight = v;
		else editor.style.lineHeight = v;
		ev.target.value = "";
	}});
	root.querySelector("[data-img-file]").addEventListener("change", function(ev) {{
		var f = ev.target.files && ev.target.files[0];
		if (!f) return;
		var reader = new FileReader();
		reader.onload = function(re) {{
			insertHtmlAtCursor('<img src="' + re.target.result + '" style="width:200px;max-width:100%;height:auto;" />');
		}};
		reader.readAsDataURL(f);
		ev.target.value = "";
	}});

	var sigSel = root.querySelector("[data-sig-pick]");
	if (sigSel) {{
		sigSel.addEventListener("change", function(ev) {{
			var idx = ev.target.value;
			if (idx === "") return;
			var s = cfg.signatures[parseInt(idx, 10)];
			if (s) {{
				insertHtmlAtCursor('<img src="data:image/png;base64,' + s.b64 + '" alt="İmza" style="width:165px;max-width:100%;height:auto;" />');
			}}
			ev.target.value = "";
		}});
	}}

	root.querySelector("[data-placeholder-pick]").addEventListener("change", function(ev) {{
		var ph = ev.target.value;
		if (!ph) return;
		var realVal = (cfg.placeholders && cfg.placeholders[ph]) ? cfg.placeholders[ph] : ph;
		insertHtmlAtCursor(realVal);
		ev.target.value = "";
	}});

	root.querySelector("[data-page-orient]").addEventListener("change", function(ev) {{
		paper.classList.toggle("is-landscape", ev.target.value === "landscape");
		updateStatus();
	}});
	root.querySelector("[data-page-margin]").addEventListener("change", function(ev) {{
		paper.classList.remove("m-normal", "m-narrow", "m-wide");
		paper.classList.add("m-" + ev.target.value);
	}});
	root.querySelector("[data-page-zoom]").addEventListener("change", function(ev) {{
		var z = parseFloat(ev.target.value) || 1;
		paper.style.transform = z === 1 ? "none" : ("scale(" + z + ")");
	}});

	updateStatus();
}})();
</script>"""
	return markup, script


# ==============================================================================
# 7. AŞAMA 4 — POWERPOINT (.PPTX) ÇOK SLAYTLI MOTORU, SUNUM MODU VE STÜDYOSU
# ==============================================================================

def _pptx_color_to_hex(color_fmt: Any, default_hex: str = "") -> str:
	if color_fmt is None:
		return default_hex
	try:
		if getattr(color_fmt, "type", None) is not None and getattr(color_fmt, "rgb", None) is not None:
			return f"#{str(color_fmt.rgb).upper()}"
	except Exception:
		pass
	return default_hex


def _fallback_load_synthetic_pptx_model(file_path: Path) -> dict[str, Any]:
	"""`presentation.xml` içermeyen sentetik/minimal `.pptx` arşivlerini bile güvenle çok slaytlı modele çevirir."""
	import xml.etree.ElementTree as ET
	import zipfile

	slides_out: list[dict[str, Any]] = []
	try:
		with zipfile.ZipFile(file_path) as zf:
			slide_files = sorted(
				[nm for nm in zf.namelist() if _re.match(r"^ppt/slides/slide\d+\.xml$", nm)],
				key=lambda s: int(_re.search(r"(\d+)", s).group(1)),  # type: ignore[union-attr]
			)
			for idx, s_nm in enumerate(slide_files):
				texts: list[str] = []
				root = ET.fromstring(zf.read(s_nm))
				for elem in root.iter():
					if elem.tag.endswith("}t") and elem.text and elem.text.strip():
						texts.append(elem.text.strip())
				elems: list[dict[str, Any]] = []
				if texts:
					elems.append({
						"id": f"el_{idx}_1",
						"type": "text",
						"x_pct": 7.0,
						"y_pct": 10.0,
						"w_pct": 86.0,
						"h_pct": 20.0,
						"text": texts[0],
						"font_family": "Calibri",
						"font_size": 28,
						"bold": True,
						"italic": False,
						"align": "left",
						"color": "#0F172A",
						"bg_color": "",
						"bullets": False,
					})
				if len(texts) > 1:
					elems.append({
						"id": f"el_{idx}_2",
						"type": "text",
						"x_pct": 7.0,
						"y_pct": 34.0,
						"w_pct": 86.0,
						"h_pct": 54.0,
						"text": "\n".join(texts[1:]),
						"font_family": "Calibri",
						"font_size": 18,
						"bold": False,
						"italic": False,
						"align": "left",
						"color": "#334155",
						"bg_color": "",
						"bullets": True,
					})
				slides_out.append({
					"bg_color": "#FFFFFF",
					"notes": "",
					"elements": elems,
				})
	except Exception:
		pass

	if not slides_out:
		slides_out.append({
			"bg_color": "#FFFFFF",
			"notes": "",
			"elements": [{
				"id": "el_0_1",
				"type": "text",
				"x_pct": 8.0, "y_pct": 35.0, "w_pct": 84.0, "h_pct": 25.0,
				"text": file_path.stem,
				"font_family": "Calibri", "font_size": 28, "bold": True, "italic": False,
				"align": "center", "color": "#0F172A", "bg_color": "", "bullets": False,
			}],
		})
	return {
		"filename": file_path.name,
		"aspect": "16:9",
		"slide_w_px": 960,
		"slide_h_px": 540,
		"active_slide": 0,
		"slides": slides_out,
	}


def load_pptx_presentation_model(file_path: Path) -> dict[str, Any]:
	"""
	PowerPoint (`.pptx`) dosyasındaki tüm slaytları, arka plan renklerini, metin kutularını,
	şekilleri, tabloları, gömülü görselleri ve konuşmacı notlarını etkileşimli JSON modeline çevirir.
	"""
	try:
		import pptx
		from pptx.enum.shapes import MSO_SHAPE_TYPE
		from pptx.enum.text import PP_ALIGN

		prs = pptx.Presentation(file_path)
	except Exception:
		return _fallback_load_synthetic_pptx_model(file_path)

	sw = float(prs.slide_width or 12192000)
	sh = float(prs.slide_height or 6858000)
	ratio = sw / max(1.0, sh)
	aspect = "4:3" if ratio < 1.5 else "16:9"
	w_px = 960
	h_px = 720 if aspect == "4:3" else 540

	align_map = {
		PP_ALIGN.CENTER: "center",
		PP_ALIGN.RIGHT: "right",
		PP_ALIGN.LEFT: "left",
	}

	slides_out: list[dict[str, Any]] = []
	for s_idx, slide in enumerate(prs.slides):
		bg_hex = "#FFFFFF"
		try:
			fill = slide.background.fill
			if fill and fill.type is not None:
				c_hex = _pptx_color_to_hex(fill.fore_color)
				if c_hex:
					bg_hex = c_hex
		except Exception:
			pass

		notes_txt = ""
		try:
			if slide.has_notes_slide and slide.notes_slide.notes_text_frame:
				notes_txt = slide.notes_slide.notes_text_frame.text or ""
		except Exception:
			notes_txt = ""

		elements: list[dict[str, Any]] = []

		def _extract_shape(shp: Any, idx_num: int) -> None:
			# Grup şekillerini aç
			if getattr(shp, "shape_type", None) == MSO_SHAPE_TYPE.GROUP:
				for sub_i, sub_s in enumerate(shp.shapes):
					_extract_shape(sub_s, idx_num * 100 + sub_i)
				return

			x_pct = round(max(0.0, min(96.0, (float(shp.left or 0) / sw) * 100.0)), 2)
			y_pct = round(max(0.0, min(96.0, (float(shp.top or 0) / sh) * 100.0)), 2)
			w_pct = round(max(4.0, min(100.0 - x_pct, (float(shp.width or (sw * 0.3)) / sw) * 100.0)), 2)
			h_pct = round(max(4.0, min(100.0 - y_pct, (float(shp.height or (sh * 0.15)) / sh) * 100.0)), 2)
			el_id = f"s{s_idx}_e{idx_num}"

			# 1. Resim
			if getattr(shp, "shape_type", None) == MSO_SHAPE_TYPE.PICTURE or hasattr(shp, "image"):
				try:
					img = shp.image
					b64 = _base64.b64encode(img.blob).decode("ascii")
					mime = str(getattr(img, "content_type", "") or "image/png")
					elements.append({
						"id": el_id,
						"type": "image",
						"x_pct": x_pct, "y_pct": y_pct, "w_pct": w_pct, "h_pct": h_pct,
						"mime": mime,
						"b64": b64,
					})
					return
				except Exception:
					pass

			# 2. Tablo
			if getattr(shp, "has_table", False):
				try:
					tbl = shp.table
					rows_data = [[c.text.strip() for c in r.cells] for r in tbl.rows]
					elements.append({
						"id": el_id,
						"type": "table",
						"x_pct": x_pct, "y_pct": y_pct, "w_pct": w_pct, "h_pct": h_pct,
						"rows": rows_data,
					})
					return
				except Exception:
					pass

			# 3. Metin Kutusu / Otomatik Şekil
			shape_bg = ""
			shape_border = ""
			shape_kind = "rect"
			try:
				if hasattr(shp, "fill") and shp.fill and shp.fill.type is not None:
					shape_bg = _pptx_color_to_hex(shp.fill.fore_color)
				if hasattr(shp, "line") and shp.line and shp.line.fill and shp.line.fill.type is not None:
					shape_border = _pptx_color_to_hex(shp.line.color)
				auto_t = str(getattr(shp, "auto_shape_type", "") or "").upper()
				if "OVAL" in auto_t or "ELLIPSE" in auto_t:
					shape_kind = "ellipse"
				elif "ROUND" in auto_t:
					shape_kind = "round_rect"
			except Exception:
				pass

			if getattr(shp, "has_text_frame", False):
				tf = shp.text_frame
				lines_txt: list[str] = []
				ff_nm = "Calibri"
				fs_pt = 24 if idx_num == 0 else 18
				is_b = (idx_num == 0)
				is_i = False
				al_s = "left"
				fg_hex = "#0F172A"
				has_bullets = False

				first_styled = False
				for p_i, p in enumerate(tf.paragraphs):
					t_clean = p.text or ""
					if t_clean.strip():
						lines_txt.append(t_clean)
					if p.level and p.level > 0:
						has_bullets = True
					if not first_styled and (t_clean.strip() or p_i == 0):
						if p.alignment in align_map:
							al_s = align_map[p.alignment]
						if p.font and p.font.size:
							fs_pt = int(round(float(p.font.size.pt)))
						if p.font and p.font.bold is not None:
							is_b = bool(p.font.bold)
						for r in p.runs:
							if r.text.strip():
								if r.font.name:
									ff_nm = str(r.font.name)
								if r.font.size:
									fs_pt = int(round(float(r.font.size.pt)))
								if r.font.bold is not None:
									is_b = bool(r.font.bold)
								if r.font.italic is not None:
									is_i = bool(r.font.italic)
								c_r = _pptx_color_to_hex(r.font.color)
								if c_r:
									fg_hex = c_r
								first_styled = True
								break

				joined_txt = "\n".join(lines_txt)
				if not joined_txt.strip() and not shape_bg:
					return
				elements.append({
					"id": el_id,
					"type": "shape" if shape_bg else "text",
					"shape_kind": shape_kind,
					"x_pct": x_pct, "y_pct": y_pct, "w_pct": w_pct, "h_pct": h_pct,
					"text": joined_txt,
					"font_family": ff_nm,
					"font_size": max(9, min(72, fs_pt)),
					"bold": is_b,
					"italic": is_i,
					"align": al_s,
					"color": fg_hex,
					"bg_color": shape_bg,
					"border_color": shape_border,
					"bullets": has_bullets,
				})
			elif shape_bg:
				elements.append({
					"id": el_id,
					"type": "shape",
					"shape_kind": shape_kind,
					"x_pct": x_pct, "y_pct": y_pct, "w_pct": w_pct, "h_pct": h_pct,
					"text": "",
					"font_family": "Calibri",
					"font_size": 16,
					"bold": False,
					"italic": False,
					"align": "center",
					"color": "#FFFFFF",
					"bg_color": shape_bg,
					"border_color": shape_border,
					"bullets": False,
				})

		for shp_i, shp_obj in enumerate(slide.shapes):
			_extract_shape(shp_obj, shp_i)

		slides_out.append({
			"bg_color": bg_hex,
			"notes": notes_txt,
			"elements": elements,
		})

	if not slides_out:
		slides_out.append({"bg_color": "#FFFFFF", "notes": "", "elements": []})

	return {
		"filename": file_path.name,
		"aspect": aspect,
		"slide_w_px": w_px,
		"slide_h_px": h_px,
		"active_slide": 0,
		"slides": slides_out,
	}


def _hex_to_pptx_rgb(hex_str: str, fallback: tuple[int, int, int] = (15, 23, 42)) -> Any:
	from pptx.dml.color import RGBColor

	h = str(hex_str or "").strip().lstrip("#")
	if len(h) == 6:
		try:
			return RGBColor(int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16))
		except Exception:
			pass
	return RGBColor(*fallback)


def save_pptx_presentation_model(
	src_path: Path | None,
	dest_path: Path,
	prs_model: dict[str, Any],
) -> None:
	"""
	Slayt Stüdyosunda düzenlenen tüm slaytları, metin kutularını, şekilleri, görselleri/imzaları,
	tabloları ve konuşmacı notlarını standart `.pptx` dosyası olarak kaydeder.
	"""
	import pptx
	from pptx.enum.shapes import MSO_SHAPE
	from pptx.enum.text import PP_ALIGN
	from pptx.util import Inches, Pt

	if dest_path.exists():
		create_document_version_backup(dest_path, reason="save")

	prs = pptx.Presentation()
	aspect = str(prs_model.get("aspect") or "16:9")
	if aspect == "4:3":
		prs.slide_width = Inches(10.0)
		prs.slide_height = Inches(7.5)
	else:
		prs.slide_width = Inches(13.333)
		prs.slide_height = Inches(7.5)

	sw = int(prs.slide_width)
	sh = int(prs.slide_height)
	blank_layout = prs.slide_layouts[6] if len(prs.slide_layouts) > 6 else prs.slide_layouts[-1]

	align_enum = {
		"left": PP_ALIGN.LEFT,
		"center": PP_ALIGN.CENTER,
		"right": PP_ALIGN.RIGHT,
	}

	for sl_spec in (prs_model.get("slides") or []):
		slide = prs.slides.add_slide(blank_layout)
		bg_col = str(sl_spec.get("bg_color") or "#FFFFFF").strip()
		if bg_col and bg_col.upper() != "#FFFFFF":
			try:
				bg_fill = slide.background.fill
				bg_fill.solid()
				bg_fill.fore_color.rgb = _hex_to_pptx_rgb(bg_col, (255, 255, 255))
			except Exception:
				pass

		notes_txt = str(sl_spec.get("notes") or "").strip()
		if notes_txt:
			try:
				slide.notes_slide.notes_text_frame.text = notes_txt
			except Exception:
				pass

		for el in (sl_spec.get("elements") or []):
			el_type = str(el.get("type") or "text")
			left = int(round(sw * float(el.get("x_pct") or 5.0) / 100.0))
			top = int(round(sh * float(el.get("y_pct") or 5.0) / 100.0))
			width = max(int(sw * 0.04), int(round(sw * float(el.get("w_pct") or 30.0) / 100.0)))
			height = max(int(sh * 0.04), int(round(sh * float(el.get("h_pct") or 12.0) / 100.0)))

			if el_type == "image":
				b64_s = str(el.get("b64") or "").strip()
				if not b64_s:
					continue
				try:
					raw_img = _base64.b64decode(b64_s)
					slide.shapes.add_picture(_io_mod.BytesIO(raw_img), left, top, width=width, height=height)
				except Exception:
					pass
				continue

			if el_type == "table":
				rows_data = el.get("rows") or [[""]]
				nr = max(1, len(rows_data))
				nc = max(1, max((len(r) for r in rows_data), default=1))
				try:
					t_shp = slide.shapes.add_table(nr, nc, left, top, width, height)
					tbl = t_shp.table
					for ri, r_vals in enumerate(rows_data):
						for ci in range(nc):
							val_c = str(r_vals[ci]) if ci < len(r_vals) else ""
							cell = tbl.cell(ri, ci)
							cell.text = val_c
							for cp in cell.text_frame.paragraphs:
								for cr in cp.runs:
									cr.font.size = Pt(13 if ri == 0 else 12)
									if ri == 0:
										cr.font.bold = True
				except Exception:
					pass
				continue

			# Metin kutusu veya dolgulu şekil
			bg_el = str(el.get("bg_color") or "").strip()
			sk = str(el.get("shape_kind") or "rect")
			if el_type == "shape" or bg_el:
				mso_k = MSO_SHAPE.OVAL if sk == "ellipse" else (MSO_SHAPE.ROUNDED_RECTANGLE if sk == "round_rect" else MSO_SHAPE.RECTANGLE)
				shp_obj = slide.shapes.add_shape(mso_k, left, top, width, height)
				if bg_el:
					shp_obj.fill.solid()
					shp_obj.fill.fore_color.rgb = _hex_to_pptx_rgb(bg_el, (226, 232, 240))
				else:
					shp_obj.fill.background()
				bd_el = str(el.get("border_color") or bg_el or "#94A3B8")
				shp_obj.line.color.rgb = _hex_to_pptx_rgb(bd_el, (148, 163, 184))
			else:
				shp_obj = slide.shapes.add_textbox(left, top, width, height)

			tf = shp_obj.text_frame
			tf.word_wrap = True
			raw_txt = str(el.get("text") or "")
			lines = raw_txt.splitlines() if raw_txt else [""]
			use_bullets = bool(el.get("bullets"))
			ff_name = str(el.get("font_family") or "Calibri")
			fs_val = float(el.get("font_size") or 18.0)
			is_b = bool(el.get("bold"))
			is_i = bool(el.get("italic"))
			al_p = align_enum.get(str(el.get("align") or "left"), PP_ALIGN.LEFT)
			fg_rgb = _hex_to_pptx_rgb(str(el.get("color") or "#0F172A"))

			for l_idx, ln_s in enumerate(lines):
				p = tf.paragraphs[0] if l_idx == 0 else tf.add_paragraph()
				p.alignment = al_p
				disp_ln = ln_s
				if use_bullets and disp_ln.strip() and not disp_ln.lstrip().startswith(("•", "-", "*")):
					disp_ln = f"• {disp_ln}"
				r = p.add_run()
				r.text = disp_ln
				r.font.name = ff_name
				r.font.size = Pt(max(8.0, min(80.0, fs_val)))
				r.font.bold = is_b
				r.font.italic = is_i
				r.font.color.rgb = fg_rgb

	prs.save(dest_path)


def _hex_to_pdf_rgb01(hex_str: str, fallback: tuple[float, float, float] = (0.06, 0.09, 0.16)) -> tuple[float, float, float]:
	h = str(hex_str or "").strip().lstrip("#")
	if len(h) == 6:
		try:
			return (int(h[0:2], 16) / 255.0, int(h[2:4], 16) / 255.0, int(h[4:6], 16) / 255.0)
		except Exception:
			pass
	return fallback


def export_pptx_model_to_pdf_bytes(prs_model: dict[str, Any], unicode_font_finder: Callable[..., str | None] | None = None) -> bytes:
	"""PowerPoint modelindeki tüm slaytları Türkçe Unicode TTF fontlarla çok sayfalı vektörel PDF'e aktarır."""
	import pymupdf

	if unicode_font_finder is None:
		import document_studio as _ds
		unicode_font_finder = _ds.find_unicode_ttf_font

	aspect = str(prs_model.get("aspect") or "16:9")
	pw, ph = (960.0, 720.0) if aspect == "4:3" else (960.0, 540.0)

	doc = pymupdf.open()
	try:
		for sl in (prs_model.get("slides") or []):
			page = doc.new_page(width=pw, height=ph)
			bg_hex = str(sl.get("bg_color") or "#FFFFFF")
			if bg_hex.upper() != "#FFFFFF":
				sh_bg = page.new_shape()
				sh_bg.draw_rect(pymupdf.Rect(0, 0, pw, ph))
				sh_bg.finish(color=None, fill=_hex_to_pdf_rgb01(bg_hex, (1, 1, 1)))
				sh_bg.commit()

			font_reg: dict[str, str] = {}

			def _get_pdf_font(fam: str, b: bool, it: bool) -> str:
				fk = f"{fam}_{int(b)}_{int(it)}"
				if fk in font_reg:
					return font_reg[fk]
				fp = unicode_font_finder(family=fam, bold=b, italic=it)
				fn = "helv"
				if fp:
					try:
						fn = f"pptf_{len(font_reg)}"
						page.insert_font(fontname=fn, fontfile=fp)
					except Exception:
						fn = "helv"
				font_reg[fk] = fn
				return fn

			for el in (sl.get("elements") or []):
				x0 = pw * float(el.get("x_pct") or 0.0) / 100.0
				y0 = ph * float(el.get("y_pct") or 0.0) / 100.0
				x1 = min(pw, x0 + pw * float(el.get("w_pct") or 20.0) / 100.0)
				y1 = min(ph, y0 + ph * float(el.get("h_pct") or 10.0) / 100.0)
				rect = pymupdf.Rect(x0, y0, max(x0 + 12, x1), max(y0 + 12, y1))
				et = str(el.get("type") or "text")

				if et == "image":
					b64_s = str(el.get("b64") or "").strip()
					if b64_s:
						try:
							page.insert_image(rect, stream=_base64.b64decode(b64_s), keep_proportion=True)
						except Exception:
							pass
					continue

				if et == "table":
					rows = el.get("rows") or []
					if not rows:
						continue
					nr = len(rows)
					nc = max((len(r) for r in rows), default=1)
					rh = rect.height / max(1, nr)
					cw = rect.width / max(1, nc)
					fn_t = _get_pdf_font("Arial", False, False)
					fn_tb = _get_pdf_font("Arial", True, False)
					for ri, r_vals in enumerate(rows):
						for ci in range(nc):
							cr = pymupdf.Rect(rect.x0 + ci * cw, rect.y0 + ri * rh, rect.x0 + (ci + 1) * cw, rect.y0 + (ri + 1) * rh)
							sh_c = page.new_shape()
							sh_c.draw_rect(cr)
							sh_c.finish(
								color=(0.58, 0.64, 0.72),
								fill=(0.92, 0.95, 0.98) if ri == 0 else (1.0, 1.0, 1.0),
								width=0.8,
							)
							sh_c.commit()
							val_s = str(r_vals[ci]) if ci < len(r_vals) else ""
							if val_s:
								page.insert_textbox(
									cr + (4, 3, -4, -2),
									val_s,
									fontsize=11 if ri == 0 else 10,
									fontname=fn_tb if ri == 0 else fn_t,
									color=(0.06, 0.09, 0.16),
								)
					continue

				bg_el = str(el.get("bg_color") or "").strip()
				bd_el = str(el.get("border_color") or "").strip()
				if bg_el or bd_el or et == "shape":
					sh_e = page.new_shape()
					if str(el.get("shape_kind") or "") == "ellipse":
						sh_e.draw_oval(rect)
					else:
						sh_e.draw_rect(rect)
					sh_e.finish(
						color=_hex_to_pdf_rgb01(bd_el or bg_el or "#CBD5E1"),
						fill=_hex_to_pdf_rgb01(bg_el, (0.95, 0.96, 0.98)) if bg_el else None,
						width=1.2,
					)
					sh_e.commit()

				raw_t = str(el.get("text") or "").strip()
				if raw_t:
					if el.get("bullets"):
						raw_t = "\n".join(
							(ln if ln.lstrip().startswith(("•", "-", "*")) else f"• {ln}") if ln.strip() else ""
							for ln in raw_t.splitlines()
						)
					fn_u = _get_pdf_font(str(el.get("font_family") or "Calibri"), bool(el.get("bold")), bool(el.get("italic")))
					al_i = {"left": 0, "center": 1, "right": 2}.get(str(el.get("align") or "left"), 0)
					fs_u = float(el.get("font_size") or 18.0)
					col_u = _hex_to_pdf_rgb01(str(el.get("color") or "#0F172A"))
					pad_r = rect + (6, 4, -6, -4)
					for _ in range(5):
						if page.insert_textbox(pad_r, raw_t, fontsize=fs_u, fontname=fn_u, color=col_u, align=al_i) >= 0:
							break
						fs_u = max(8.0, fs_u - 2.0)

		return doc.tobytes(garbage=3, deflate=True)
	finally:
		doc.close()


def create_new_pptx_in_depot(evrak_dir: Path, title: str, app_cfg: dict[str, str], unique_path_fn: Callable[[Path, str, str], Path]) -> Path:
	"""Evrak Deposunda sıfırdan 2 slaytlık profesyonel bir Okul Reviri PowerPoint (`.pptx`) sunumu oluşturur."""
	from datetime import date as _date

	evrak_dir.mkdir(parents=True, exist_ok=True)
	school_nm = str(app_cfg.get("school_name") or "Okul Reviri")
	nurse_nm = str(app_cfg.get("nurse_name") or "Okul Revir Sorumlusu")
	today_tr = _date.today().strftime("%d.%m.%Y")
	clean_title = title or "Okul Sağlığı ve Hijyen Sunumu"
	target = unique_path_fn(evrak_dir, clean_title, ".pptx")

	starter_model = {
		"aspect": "16:9",
		"slides": [
			{
				"bg_color": "#F8FAFC",
				"notes": "Açılış slaydı: Okul sağlığı bilgilendirme sunumu.",
				"elements": [
					{
						"id": "s0_banner", "type": "shape", "shape_kind": "round_rect",
						"x_pct": 6.0, "y_pct": 8.0, "w_pct": 88.0, "h_pct": 14.0,
						"text": school_nm.upper(),
						"font_family": "Calibri", "font_size": 18, "bold": True, "italic": False,
						"align": "center", "color": "#FFFFFF", "bg_color": "#0F766E", "bullets": False,
					},
					{
						"id": "s0_title", "type": "text",
						"x_pct": 8.0, "y_pct": 32.0, "w_pct": 84.0, "h_pct": 24.0,
						"text": clean_title,
						"font_family": "Calibri", "font_size": 34, "bold": True, "italic": False,
						"align": "center", "color": "#0F172A", "bg_color": "", "bullets": False,
					},
					{
						"id": "s0_sub", "type": "text",
						"x_pct": 12.0, "y_pct": 64.0, "w_pct": 76.0, "h_pct": 16.0,
						"text": f"Hazırlayan: {nurse_nm}  ·  Tarih: {today_tr}",
						"font_family": "Calibri", "font_size": 16, "bold": False, "italic": False,
						"align": "center", "color": "#475569", "bg_color": "", "bullets": False,
					},
				],
			},
			{
				"bg_color": "#FFFFFF",
				"notes": "Temel başlıkları öğrencilerle paylaşın.",
				"elements": [
					{
						"id": "s1_hdr", "type": "text",
						"x_pct": 6.0, "y_pct": 7.0, "w_pct": 88.0, "h_pct": 13.0,
						"text": "Sunum Başlıkları ve Hedefler",
						"font_family": "Calibri", "font_size": 26, "bold": True, "italic": False,
						"align": "left", "color": "#0F766E", "bg_color": "", "bullets": False,
					},
					{
						"id": "s1_body", "type": "text",
						"x_pct": 7.0, "y_pct": 24.0, "w_pct": 86.0, "h_pct": 62.0,
						"text": "Kişisel hijyen ve doğru el yıkama adımları\nDengeli beslenme ve su tüketiminin önemi\nOkul reviri başvuru ve acil durum kuralları",
						"font_family": "Calibri", "font_size": 20, "bold": False, "italic": False,
						"align": "left", "color": "#1E293B", "bg_color": "", "bullets": True,
					},
				],
			},
		],
	}
	save_pptx_presentation_model(None, target, starter_model)
	return target


def render_pptx_multislide_preview_html(file_path: Path) -> str:
	"""
	`open_document_preview_dialog` için tüm slaytları küçük resim şeridi, ileri/geri gezinme,
	konuşmacı notları ve tam ekran slayt gösterisiyle sunan bağımsız HTML sayfası üretir.
	"""
	model = load_pptx_presentation_model(file_path)
	model_json = json.dumps(model, ensure_ascii=False).replace("</", "<\\/")
	aspect_css = "4 / 3" if model.get("aspect") == "4:3" else "16 / 9"
	return f"""<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="utf-8">
<style>
* {{ box-sizing: border-box; }}
body {{ margin: 0; padding: 12px; background: #0f172a; color: #f8fafc; font-family: -apple-system, "Segoe UI", Calibri, Arial, sans-serif; }}
.bar {{ display: flex; justify-content: space-between; align-items: center; gap: 8px; margin-bottom: 10px; flex-wrap: wrap; }}
.btn {{ background: #334155; color: #ffffff; border: 1px solid #475569; border-radius: 6px; padding: 6px 12px; font-size: 12.5px; font-weight: 700; cursor: pointer; }}
.btn:hover {{ background: #475569; }}
.btn.orange {{ background: #ea580c; border-color: #c2410c; }}
.btn.orange:hover {{ background: #c2410c; }}
.stage-wrap {{ width: 100%; max-width: 880px; margin: 0 auto; aspect-ratio: {aspect_css}; background: #ffffff; border-radius: 6px; position: relative; overflow: hidden; box-shadow: 0 16px 40px rgba(0,0,0,0.45); color: #0f172a; }}
.thumbs {{ display: flex; gap: 8px; overflow-x: auto; padding: 10px 0 4px 0; max-width: 880px; margin: 0 auto; }}
.thumb {{ min-width: 96px; padding: 6px 8px; border-radius: 6px; background: #1e293b; border: 2px solid #334155; color: #cbd5e1; font-size: 11px; font-weight: 700; cursor: pointer; text-align: center; }}
.thumb.active {{ border-color: #f97316; color: #ffffff; background: #431407; }}
.notes {{ max-width: 880px; margin: 8px auto 0 auto; padding: 8px 12px; background: #1e293b; border-radius: 6px; font-size: 12px; color: #cbd5e1; }}
</style>
</head>
<body>
<div class="bar">
	<div style="display:flex;align-items:center;gap:6px;">
		<button class="btn" onclick="go(-1)">◀ Önceki</button>
		<span id="lbl" style="font-size:13px;font-weight:700;padding:0 8px;">Slayt 1</span>
		<button class="btn" onclick="go(1)">Sonraki ▶</button>
	</div>
	<button class="btn orange" onclick="startFs()">▶ Tam Ekran Sunumu Başlat</button>
</div>
<div id="stage" class="stage-wrap"></div>
<div id="thumbs" class="thumbs"></div>
<div id="notes" class="notes" style="display:none;"></div>
<script>
var prs = {model_json};
var cur = 0;
var stage = document.getElementById("stage");
function renderSlide() {{
	var slides = prs.slides || [];
	if (!slides.length) return;
	cur = Math.max(0, Math.min(slides.length - 1, cur));
	var sl = slides[cur];
	document.getElementById("lbl").textContent = "📙 Slayt " + (cur + 1) + " / " + slides.length;
	stage.style.background = sl.bg_color || "#ffffff";
	var scale = (stage.getBoundingClientRect().width || 860) / (prs.slide_w_px || 960);
	var html = [];
	(sl.elements || []).forEach(function(el) {{
		var st = "position:absolute;left:" + el.x_pct + "%;top:" + el.y_pct + "%;width:" + el.w_pct + "%;height:" + el.h_pct + "%;";
		if (el.type === "image") {{
			html.push('<img src="data:' + (el.mime || 'image/png') + ';base64,' + el.b64 + '" style="' + st + 'object-fit:contain;"/>');
		}} else if (el.type === "table") {{
			var trs = (el.rows || []).map(function(r, ri) {{
				return "<tr>" + r.map(function(c) {{ return "<td style='border:1px solid #94a3b8;padding:4px 6px;" + (ri===0?"background:#f1f5f9;font-weight:700;":"") + "'>" + String(c).replace(/</g,"&lt;") + "</td>"; }}).join("") + "</tr>";
			}}).join("");
			html.push('<div style="' + st + 'overflow:auto;"><table style="width:100%;height:100%;border-collapse:collapse;font-size:' + Math.max(9, Math.round(13*scale)) + 'px;">' + trs + '</table></div>');
		}} else {{
			var rad = el.shape_kind === "ellipse" ? "50%" : (el.shape_kind === "round_rect" ? "10px" : "2px");
			var bg = el.bg_color ? ("background:" + el.bg_color + ";") : "";
			var bd = el.border_color ? ("border:1.5px solid " + el.border_color + ";") : "";
			var fs = Math.max(9, Math.round((el.font_size || 18) * 1.28 * scale));
			var lines = String(el.text || "").split("\\n").map(function(ln) {{
				var esc = ln.replace(/&/g,"&amp;").replace(/</g,"&lt;");
				return (el.bullets && esc.trim()) ? ("• " + esc) : esc;
			}}).join("<br/>");
			html.push('<div style="' + st + bg + bd + 'border-radius:' + rad + ';padding:6px 10px;overflow:hidden;font-family:' + (el.font_family||'Calibri') + ',sans-serif;font-size:' + fs + 'px;font-weight:' + (el.bold?'700':'400') + ';font-style:' + (el.italic?'italic':'normal') + ';text-align:' + (el.align||'left') + ';color:' + (el.color||'#0f172a') + ';display:flex;flex-direction:column;justify-content:' + (el.bg_color?'center':'flex-start') + ';"><div>' + lines + '</div></div>');
		}}
	}});
	stage.innerHTML = html.join("");
	var tw = document.getElementById("thumbs");
	tw.innerHTML = slides.map(function(s, i) {{
		var t0 = ((s.elements || [])[0] && (s.elements[0].text || "")) ? s.elements[0].text.slice(0, 18) : ("Slayt " + (i+1));
		return '<div class="thumb' + (i===cur?' active':'') + '" onclick="cur=' + i + ';renderSlide()">#' + (i+1) + '<br/>' + t0.replace(/</g,"&lt;") + '</div>';
	}}).join("");
	var nb = document.getElementById("notes");
	if (sl.notes && sl.notes.trim()) {{ nb.style.display = "block"; nb.textContent = "🎤 Konuşmacı Notu: " + sl.notes; }}
	else nb.style.display = "none";
}}
function go(d) {{ cur += d; renderSlide(); }}
function startFs() {{ if (stage.requestFullscreen) stage.requestFullscreen(); }}
window.addEventListener("keydown", function(e) {{
	if (e.key === "ArrowRight" || e.key === " ") go(1);
	else if (e.key === "ArrowLeft") go(-1);
}});
window.addEventListener("resize", renderSlide);
renderSlide();
</script>
</body>
</html>"""


def build_pptx_ribbon_studio_widget(
	*,
	widget_id: str,
	sync_key: str,
	prs_model: dict[str, Any],
	default_copy_stem: str,
	saved_signatures: list[dict[str, Any]],
) -> tuple[str, str]:
	"""
	Sol slayt gezgini, üst PowerPoint Şerit Menüsü (Ribbon), orta 16:9 / 4:3 sürükle-bırak & çift tıkla
	düzenle slayt tuvali, alt konuşmacı notları ve tam ekran slayt gösterisi içeren PowerPoint Stüdyosu üretir.
	"""
	esc_id = html.escape(widget_id, quote=True)
	esc_sync = html.escape(sync_key, quote=True)
	esc_stem = html.escape(default_copy_stem, quote=True)

	sigs_payload = [
		{"name": str(s.get("name") or "İmza"), "b64": _base64.b64encode(s["bytes"]).decode("ascii")}
		for s in (saved_signatures or [])[:15]
		if s.get("bytes")
	]
	sig_opts = "".join(f'<option value="{i}">🖋️ {html.escape(s["name"])}</option>' for i, s in enumerate(sigs_payload))
	sig_sel_html = f'<select class="rx-pp-sel" data-pp-sig><option value="">🖋️ PNG İmza...</option>{sig_opts}</select>' if sigs_payload else ""

	markup = f"""
<style>
.revir-field:has(input[data-key="{esc_sync}"]) {{ display: none !important; }}
.rx-pp-shell {{
	border: 1px solid var(--line, #cbd5e1);
	border-radius: 10px;
	background: #f8fafc;
	box-shadow: 0 6px 20px rgba(15,23,42,0.08);
	overflow: hidden;
	display: flex;
	flex-direction: column;
	user-select: none;
}}
.rx-pp-ribbon {{
	background: linear-gradient(180deg, #fff7ed 0%, #ffedd5 100%);
	border-bottom: 1px solid #fdba74;
	padding: 6px 10px;
	display: flex; flex-wrap: wrap; align-items: center; gap: 5px;
}}
.rx-pp-grp {{
	display: inline-flex; align-items: center; gap: 3px;
	padding-right: 7px; margin-right: 3px; border-right: 1px solid #fdba74;
}}
.rx-pp-grp:last-child {{ border-right: none; }}
.rx-pp-btn {{
	height: 28px; min-width: 28px; padding: 0 7px;
	border: 1px solid transparent; border-radius: 5px;
	background: transparent; color: #431407;
	font-size: 12px; font-weight: 600; cursor: pointer;
	display: inline-flex; align-items: center; justify-content: center; gap: 3px;
}}
.rx-pp-btn:hover {{ background: #fed7aa; border-color: #fb923c; }}
.rx-pp-btn.active {{ background: #fdba74; border-color: #ea580c; color: #431407; }}
.rx-pp-btn.primary {{ background: #ea580c; color: #ffffff; border-color: #c2410c; font-weight: 700; padding: 0 11px; }}
.rx-pp-btn.primary:hover {{ background: #c2410c; }}
.rx-pp-btn.sec {{ background: #ffffff; border-color: #cbd5e1; color: #0f172a; padding: 0 8px; }}
.rx-pp-btn.sec:hover {{ background: #f1f5f9; }}
.rx-pp-sel {{
	height: 28px; border: 1px solid #cbd5e1; border-radius: 5px;
	background: #ffffff; color: #0f172a; font-size: 12px; padding: 0 6px;
}}
.rx-pp-color {{ width: 24px; height: 24px; padding: 1px; border: 1px solid #cbd5e1; border-radius: 4px; background: #ffffff; cursor: pointer; }}
.rx-pp-body {{
	display: flex;
	height: 540px;
	background: #cbd5e1;
}}
.rx-pp-sidebar {{
	width: 195px;
	min-width: 195px;
	background: #f1f5f9;
	border-right: 1px solid #cbd5e1;
	padding: 8px;
	overflow-y: auto;
	display: flex;
	flex-direction: column;
	gap: 8px;
}}
.rx-pp-thumb {{
	background: #ffffff;
	border: 2px solid #cbd5e1;
	border-radius: 6px;
	padding: 6px;
	cursor: pointer;
	position: relative;
	min-height: 78px;
	display: flex;
	flex-direction: column;
	justify-content: space-between;
}}
.rx-pp-thumb.active {{ border-color: #ea580c; box-shadow: 0 0 0 2px rgba(234,88,12,0.2); }}
.rx-pp-workspace {{
	flex: 1;
	display: flex;
	flex-direction: column;
	overflow: hidden;
}}
.rx-pp-canvas-host {{
	flex: 1;
	display: flex;
	align-items: center;
	justify-content: center;
	padding: 16px;
	overflow: auto;
	background: #94a3b8;
}}
.rx-pp-slide {{
	width: 100%;
	max-width: 780px;
	aspect-ratio: 16 / 9;
	background: #ffffff;
	box-shadow: 0 14px 36px rgba(15,23,42,0.28);
	border-radius: 3px;
	position: relative;
	overflow: hidden;
}}
.rx-pp-slide.is-43 {{ aspect-ratio: 4 / 3; max-width: 660px; }}
.rx-pp-el {{
	position: absolute;
	box-sizing: border-box;
	cursor: move;
	border: 1px dashed transparent;
}}
.rx-pp-el:hover {{ border-color: rgba(234,88,12,0.55); }}
.rx-pp-el.selected {{ border: 2px solid #ea580c !important; z-index: 9; }}
.rx-pp-handle {{
	display: none;
	position: absolute; right: -5px; bottom: -5px;
	width: 11px; height: 11px; background: #ea580c; border: 1.5px solid #ffffff;
	border-radius: 2px; cursor: nwse-resize; z-index: 12;
}}
.rx-pp-el.selected .rx-pp-handle {{ display: block; }}
.rx-pp-notes {{
	height: 72px;
	background: #ffffff;
	border-top: 1px solid #cbd5e1;
	padding: 6px 10px;
	display: flex;
	align-items: center;
	gap: 8px;
}}
.rx-pp-notes textarea {{
	flex: 1; height: 54px; border: 1px solid #cbd5e1; border-radius: 6px;
	padding: 5px 8px; font-size: 12px; resize: none; font-family: inherit;
}}
</style>

<div id="{esc_id}" class="rx-pp-shell" data-sync-key="{esc_sync}">
	<div class="rx-pp-ribbon">
		<div class="rx-pp-grp">
			<button type="button" class="rx-pp-btn primary" data-act="save_over" data-office-shortcut-save="1" title="Sunumu (.pptx) kaydet (Ctrl+S)">💾 Kaydet</button>
			<input type="text" class="rx-pp-sel" data-copy-stem value="{esc_stem}" style="width:128px;" title="Farklı Kaydet / PDF Dosya Adı"/>
			<button type="button" class="rx-pp-btn sec" data-act="save_copy" title="Yeni PowerPoint (.pptx) kopyası kaydet">📙 Farklı Kaydet</button>
			<button type="button" class="rx-pp-btn sec" data-act="save_pdf" title="Tüm slaytları çok sayfalı vektörel PDF olarak kaydet">📑 PDF</button>
			<button type="button" class="rx-pp-btn primary" style="background:#0f766e;border-color:#115e59;" data-act="present_fs" title="Tam Ekran Slayt Gösterisini Başlat">▶ Sunumu Başlat</button>
		</div>
		<div class="rx-pp-grp">
			<button type="button" class="rx-pp-btn" data-act="undo" title="Geri Al (Ctrl+Z)">↩</button>
			<button type="button" class="rx-pp-btn" data-act="redo" title="Yinele (Ctrl+Y)">↪</button>
		</div>
		<div class="rx-pp-grp">
			<select class="rx-pp-sel" data-add-slide-tpl title="Yeni Slayt Düzeni Seçerek Ekle">
				<option value="">➕ Yeni Slayt...</option>
				<option value="title_body">📄 Başlık + İçerik</option>
				<option value="title_only">🏷️ Başlık Slaydı</option>
				<option value="two_col">◫ İki Sütun</option>
				<option value="blank">⬜ Boş Slayt</option>
			</select>
			<button type="button" class="rx-pp-btn" data-act="dup_slide" title="Aktif Slaydı Çoğalt">📋</button>
			<button type="button" class="rx-pp-btn" data-act="move_up" title="Slaydı Yukarı Taşı">⬆️</button>
			<button type="button" class="rx-pp-btn" data-act="move_down" title="Slaydı Aşağı Taşı">⬇️</button>
			<button type="button" class="rx-pp-btn" data-act="del_slide" title="Aktif Slaydı Sil">🗑️</button>
		</div>
		<div class="rx-pp-grp">
			<button type="button" class="rx-pp-btn sec" data-act="add_text" title="Slayda Metin Kutusu Ekle">+Metin</button>
			<button type="button" class="rx-pp-btn sec" data-act="add_shape" title="Renkli Kutu / Şekil Ekle">+Şekil</button>
			<button type="button" class="rx-pp-btn sec" data-act="add_circle" title="Daire / Rozet Şekli Ekle">+Daire</button>
			<button type="button" class="rx-pp-btn sec" data-act="add_table" title="Slayda Tablo Ekle">+Tablo</button>
			<button type="button" class="rx-pp-btn sec" data-act="add_img_btn" title="Slayda Görsel/Logo Ekle">+Resim</button>
			<input type="file" accept="image/*" data-pp-img-inp style="display:none;"/>
			{sig_sel_html}
			<button type="button" class="rx-pp-btn" data-act="del_el" title="Seçili Kutuyu/Görseli Sil">✖ Öğe Sil</button>
		</div>
		<div class="rx-pp-grp">
			<select class="rx-pp-sel" data-el-ff title="Yazı Tipi">
				<option value="Calibri">Calibri</option>
				<option value="Arial">Arial</option>
				<option value="Times New Roman">Times New Roman</option>
				<option value="Verdana">Verdana</option>
			</select>
			<select class="rx-pp-sel" data-el-fs title="Punto">
				<option value="12">12</option>
				<option value="16">16</option>
				<option value="18" selected>18</option>
				<option value="22">22</option>
				<option value="28">28</option>
				<option value="34">34</option>
				<option value="42">42</option>
			</select>
			<button type="button" class="rx-pp-btn" data-act="el_bold" title="Kalın"><b>K</b></button>
			<button type="button" class="rx-pp-btn" data-act="el_italic" title="İtalik"><i>T</i></button>
			<button type="button" class="rx-pp-btn" data-act="el_bullets" title="Madde İşaretleri">•</button>
			<button type="button" class="rx-pp-btn" data-act="al_left" title="Sola Hizala">⬅</button>
			<button type="button" class="rx-pp-btn" data-act="al_center" title="Ortala">⬌</button>
			<button type="button" class="rx-pp-btn" data-act="al_right" title="Sağa Hizala">➡</button>
			<label style="font-size:11px;font-weight:700;display:inline-flex;align-items:center;gap:2px;" title="Yazı Rengi">
				A<input type="color" class="rx-pp-color" data-el-fg value="#0f172a"/>
			</label>
			<label style="font-size:11px;font-weight:700;display:inline-flex;align-items:center;gap:2px;" title="Şekil Dolgu Rengi">
				🪣<input type="color" class="rx-pp-color" data-el-bg value="#0f766e"/>
			</label>
			<label style="font-size:11px;font-weight:700;display:inline-flex;align-items:center;gap:2px;" title="Slayt Arka Plan Rengi">
				🖼️<input type="color" class="rx-pp-color" data-slide-bg value="#ffffff"/>
			</label>
			<select class="rx-pp-sel" data-pp-aspect title="Slayt Boyut Oranı">
				<option value="16:9" {"selected" if prs_model.get("aspect") != "4:3" else ""}>16:9 Geniş</option>
				<option value="4:3" {"selected" if prs_model.get("aspect") == "4:3" else ""}>4:3 Standart</option>
			</select>
		</div>
	</div>

	<div class="rx-pp-body">
		<div class="rx-pp-sidebar" data-thumb-list></div>
		<div class="rx-pp-workspace">
			<div class="rx-pp-canvas-host">
				<div class="rx-pp-slide{" is-43" if prs_model.get("aspect") == "4:3" else ""}" data-slide-canvas></div>
			</div>
			<div class="rx-pp-notes">
				<span style="font-size:11.5px;font-weight:700;color:#475569;white-space:nowrap;">🎤 Konuşmacı Notu:</span>
				<textarea data-notes-inp placeholder="Bu slayt için sunum / konuşmacı notlarını buraya yazabilirsiniz..."></textarea>
			</div>
		</div>
	</div>
</div>
"""

	cfg_js = json.dumps(
		{
			"widgetId": widget_id,
			"prs": prs_model,
			"signatures": sigs_payload,
		},
		ensure_ascii=False,
	).replace("</", "<\\/")

	script = f"""<script>
(function() {{
	var cfg = {cfg_js};
	var root = document.getElementById(cfg.widgetId);
	if (!root || root.dataset.ppBound === "1") return;
	root.dataset.ppBound = "1";

	var syncKey = root.dataset.syncKey;
	var prs = cfg.prs;
	if (!prs.slides || !prs.slides.length) prs.slides = [{{ bg_color: "#FFFFFF", notes: "", elements: [] }}];
	prs.active_slide = prs.active_slide || 0;

	var thumbList = root.querySelector("[data-thumb-list]");
	var canvas = root.querySelector("[data-slide-canvas]");
	var notesInp = root.querySelector("[data-notes-inp]");
	var copyStemInp = root.querySelector("[data-copy-stem]");

	var selElIdx = null;
	var editingIdx = null;
	var dragInfo = null;
	var undoStack = [];
	var redoStack = [];

	function curSlide() {{ return prs.slides[prs.active_slide] || prs.slides[0]; }}
	function pushUndo() {{
		undoStack.push(JSON.stringify(prs));
		if (undoStack.length > 30) undoStack.shift();
		redoStack = [];
	}}

	function renderThumbs() {{
		thumbList.innerHTML = "";
		prs.slides.forEach(function(sl, i) {{
			var d = document.createElement("div");
			d.className = "rx-pp-thumb" + (i === prs.active_slide ? " active" : "");
			d.style.background = sl.bg_color || "#ffffff";
			var firstTxt = "";
			(sl.elements || []).forEach(function(e) {{ if (!firstTxt && e.text) firstTxt = e.text.split("\\n")[0]; }});
			d.innerHTML = '<div style="font-size:11px;font-weight:800;color:#ea580c;">Slayt ' + (i + 1) + '</div>' +
				'<div style="font-size:11px;font-weight:600;color:#1e293b;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;">' +
				(firstTxt || "(Görsel / Boş)").replace(/</g, "&lt;") + '</div>' +
				'<div style="font-size:9.5px;color:#64748b;">' + ((sl.elements || []).length) + ' öğe</div>';
			d.addEventListener("click", function() {{
				prs.active_slide = i;
				selElIdx = null;
				editingIdx = null;
				renderAll();
			}});
			thumbList.appendChild(d);
		}});
	}}

	function renderCanvas() {{
		var sl = curSlide();
		canvas.classList.toggle("is-43", prs.aspect === "4:3");
		canvas.style.background = sl.bg_color || "#ffffff";
		notesInp.value = sl.notes || "";
		root.querySelector("[data-slide-bg]").value = (sl.bg_color || "#ffffff").slice(0, 7);

		var cw = canvas.getBoundingClientRect().width || 760;
		var scale = cw / (prs.aspect === "4:3" ? 960 : 960);

		canvas.innerHTML = "";
		(sl.elements || []).forEach(function(el, idx) {{
			var box = document.createElement("div");
			box.className = "rx-pp-el" + (selElIdx === idx ? " selected" : "");
			box.dataset.elIdx = String(idx);
			box.style.left = el.x_pct + "%";
			box.style.top = el.y_pct + "%";
			box.style.width = el.w_pct + "%";
			box.style.height = el.h_pct + "%";

			if (el.type === "image") {{
				var img = document.createElement("img");
				img.src = "data:" + (el.mime || "image/png") + ";base64," + el.b64;
				img.style.cssText = "width:100%;height:100%;object-fit:contain;pointer-events:none;";
				box.appendChild(img);
			}} else if (el.type === "table") {{
				var tbl = document.createElement("table");
				tbl.style.cssText = "width:100%;height:100%;border-collapse:collapse;font-size:" + Math.max(9, Math.round(13 * scale)) + "px;background:#ffffff;";
				(el.rows || []).forEach(function(row, ri) {{
					var tr = document.createElement("tr");
					row.forEach(function(cellVal, ci) {{
						var td = document.createElement("td");
						td.style.cssText = "border:1px solid #94a3b8;padding:3px 6px;" + (ri === 0 ? "background:#f1f5f9;font-weight:700;" : "");
						td.textContent = cellVal;
						td.addEventListener("dblclick", function(ev) {{
							ev.stopPropagation();
							var nv = window.prompt("Hücre değeri:", cellVal);
							if (nv !== null) {{
								pushUndo();
								el.rows[ri][ci] = nv;
								renderCanvas();
							}}
						}});
						tr.appendChild(td);
					}});
					tbl.appendChild(tr);
				}});
				box.appendChild(tbl);
			}} else {{
				var rad = el.shape_kind === "ellipse" ? "50%" : (el.shape_kind === "round_rect" ? "10px" : "3px");
				box.style.borderRadius = rad;
				if (el.bg_color) box.style.background = el.bg_color;
				if (el.border_color) box.style.border = "1.5px solid " + el.border_color;
				box.style.padding = "6px 10px";
				box.style.fontFamily = (el.font_family || "Calibri") + ", sans-serif";
				box.style.fontSize = Math.max(9, Math.round((el.font_size || 18) * 1.25 * scale)) + "px";
				box.style.fontWeight = el.bold ? "700" : "400";
				box.style.fontStyle = el.italic ? "italic" : "normal";
				box.style.textAlign = el.align || "left";
				box.style.color = el.color || "#0f172a";
				box.style.display = "flex";
				box.style.flexDirection = "column";
				box.style.justifyContent = el.bg_color ? "center" : "flex-start";
				box.style.overflow = "hidden";

				var contentDiv = document.createElement("div");
				contentDiv.style.outline = "none";
				contentDiv.style.width = "100%";
				if (editingIdx === idx) {{
					contentDiv.contentEditable = "true";
					contentDiv.innerText = el.text || "";
					contentDiv.style.cursor = "text";
					contentDiv.addEventListener("blur", function() {{
						el.text = contentDiv.innerText;
						editingIdx = null;
						renderAll();
					}});
					setTimeout(function() {{ contentDiv.focus(); }}, 20);
				}} else {{
					var lines = String(el.text || "").split("\\n").map(function(ln) {{
						var esc = ln.replace(/&/g, "&amp;").replace(/</g, "&lt;");
						return (el.bullets && esc.trim() && !/^[•\\-*]/.test(esc.trim())) ? ("• " + esc) : esc;
					}});
					contentDiv.innerHTML = lines.join("<br/>") || '<span style="opacity:0.4;">(Çift tıklayıp yazın)</span>';
				}}
				box.appendChild(contentDiv);
			}}

			var hnd = document.createElement("span");
			hnd.className = "rx-pp-handle";
			hnd.dataset.resizeIdx = String(idx);
			box.appendChild(hnd);

			box.addEventListener("dblclick", function(ev) {{
				if (el.type === "text" || el.type === "shape") {{
					ev.stopPropagation();
					selElIdx = idx;
					editingIdx = idx;
					renderCanvas();
				}}
			}});

			canvas.appendChild(box);
		}});
		syncRibbonToSelected();
	}}

	function syncRibbonToSelected() {{
		var sl = curSlide();
		var el = (selElIdx !== null && sl.elements[selElIdx]) ? sl.elements[selElIdx] : null;
		root.querySelector('[data-act="el_bold"]').classList.toggle("active", !!(el && el.bold));
		root.querySelector('[data-act="el_italic"]').classList.toggle("active", !!(el && el.italic));
		root.querySelector('[data-act="el_bullets"]').classList.toggle("active", !!(el && el.bullets));
		if (el && el.font_family) root.querySelector("[data-el-ff]").value = el.font_family;
		if (el && el.font_size) root.querySelector("[data-el-fs]").value = String(el.font_size);
		if (el && el.color) root.querySelector("[data-el-fg]").value = el.color.slice(0, 7);
	}}

	function renderAll() {{
		renderThumbs();
		renderCanvas();
	}}

	// Tuval Sürükle & Boyutlandır
	canvas.addEventListener("mousedown", function(ev) {{
		if (editingIdx !== null) return;
		var resH = ev.target.closest ? ev.target.closest("[data-resize-idx]") : null;
		var box = ev.target.closest ? ev.target.closest("[data-el-idx]") : null;
		var cr = canvas.getBoundingClientRect();
		if (resH && box) {{
			ev.preventDefault(); ev.stopPropagation();
			var idx = parseInt(resH.dataset.resizeIdx, 10);
			selElIdx = idx;
			pushUndo();
			var el = curSlide().elements[idx];
			dragInfo = {{ mode: "resize", el: el, dom: box, sx: ev.clientX, sy: ev.clientY, ow: el.w_pct, oh: el.h_pct, cw: cr.width, ch: cr.height }};
			return;
		}}
		if (box) {{
			ev.preventDefault(); ev.stopPropagation();
			var idx2 = parseInt(box.dataset.elIdx, 10);
			selElIdx = idx2;
			pushUndo();
			var el2 = curSlide().elements[idx2];
			dragInfo = {{ mode: "move", el: el2, dom: box, sx: ev.clientX, sy: ev.clientY, ox: el2.x_pct, oy: el2.y_pct, cw: cr.width, ch: cr.height }};
			canvas.querySelectorAll(".rx-pp-el").forEach(function(n, ni) {{ n.classList.toggle("selected", ni === idx2); }});
			syncRibbonToSelected();
			return;
		}}
		selElIdx = null;
		renderCanvas();
	}});

	window.addEventListener("mousemove", function(ev) {{
		if (!dragInfo) return;
		var dxPct = ((ev.clientX - dragInfo.sx) / Math.max(1, dragInfo.cw)) * 100.0;
		var dyPct = ((ev.clientY - dragInfo.sy) / Math.max(1, dragInfo.ch)) * 100.0;
		if (dragInfo.mode === "move") {{
			dragInfo.el.x_pct = Math.round(Math.max(0, Math.min(95, dragInfo.ox + dxPct)) * 10) / 10;
			dragInfo.el.y_pct = Math.round(Math.max(0, Math.min(95, dragInfo.oy + dyPct)) * 10) / 10;
			dragInfo.dom.style.left = dragInfo.el.x_pct + "%";
			dragInfo.dom.style.top = dragInfo.el.y_pct + "%";
		}} else {{
			dragInfo.el.w_pct = Math.round(Math.max(5, Math.min(100 - dragInfo.el.x_pct, dragInfo.ow + dxPct)) * 10) / 10;
			dragInfo.el.h_pct = Math.round(Math.max(5, Math.min(100 - dragInfo.el.y_pct, dragInfo.oh + dyPct)) * 10) / 10;
			dragInfo.dom.style.width = dragInfo.el.w_pct + "%";
			dragInfo.dom.style.height = dragInfo.el.h_pct + "%";
		}}
	}});

	window.addEventListener("mouseup", function() {{
		if (dragInfo) {{ dragInfo = null; renderThumbs(); }}
	}});

	notesInp.addEventListener("input", function() {{ curSlide().notes = notesInp.value; }});

	function mutateSelectedEl(fn) {{
		var sl = curSlide();
		if (selElIdx === null || !sl.elements[selElIdx]) return;
		pushUndo();
		fn(sl.elements[selElIdx]);
		renderAll();
	}}

	root.addEventListener("click", function(ev) {{
		var btn = ev.target.closest ? ev.target.closest("[data-act]") : null;
		if (!btn) return;
		var act = btn.dataset.act;
		var sl = curSlide();

		if (act === "undo") {{
			if (!undoStack.length) return;
			redoStack.push(JSON.stringify(prs));
			prs = JSON.parse(undoStack.pop());
			selElIdx = null; renderAll();
		}} else if (act === "redo") {{
			if (!redoStack.length) return;
			undoStack.push(JSON.stringify(prs));
			prs = JSON.parse(redoStack.pop());
			selElIdx = null; renderAll();
		}} else if (act === "dup_slide") {{
			pushUndo();
			prs.slides.splice(prs.active_slide + 1, 0, JSON.parse(JSON.stringify(sl)));
			prs.active_slide++;
			renderAll();
		}} else if (act === "move_up" && prs.active_slide > 0) {{
			pushUndo();
			var tmp = prs.slides[prs.active_slide - 1];
			prs.slides[prs.active_slide - 1] = sl;
			prs.slides[prs.active_slide] = tmp;
			prs.active_slide--;
			renderAll();
		}} else if (act === "move_down" && prs.active_slide < prs.slides.length - 1) {{
			pushUndo();
			var tmp2 = prs.slides[prs.active_slide + 1];
			prs.slides[prs.active_slide + 1] = sl;
			prs.slides[prs.active_slide] = tmp2;
			prs.active_slide++;
			renderAll();
		}} else if (act === "del_slide") {{
			if (prs.slides.length <= 1) {{ window.alert("Sunumda en az 1 slayt kalmalıdır."); return; }}
			pushUndo();
			prs.slides.splice(prs.active_slide, 1);
			prs.active_slide = Math.max(0, prs.active_slide - 1);
			selElIdx = null; renderAll();
		}} else if (act === "add_text") {{
			pushUndo();
			sl.elements.push({{ id: "t_" + Date.now(), type: "text", x_pct: 12, y_pct: 25, w_pct: 60, h_pct: 18, text: "Yeni Metin Kutusu", font_family: "Calibri", font_size: 20, bold: false, italic: false, align: "left", color: "#0F172A", bg_color: "", bullets: false }});
			selElIdx = sl.elements.length - 1; renderAll();
		}} else if (act === "add_shape" || act === "add_circle") {{
			pushUndo();
			sl.elements.push({{ id: "sh_" + Date.now(), type: "shape", shape_kind: act === "add_circle" ? "ellipse" : "round_rect", x_pct: 28, y_pct: 30, w_pct: act === "add_circle" ? 22 : 42, h_pct: 22, text: "Başlık / Vurgu", font_family: "Calibri", font_size: 18, bold: true, italic: false, align: "center", color: "#FFFFFF", bg_color: "#0F766E", bullets: false }});
			selElIdx = sl.elements.length - 1; renderAll();
		}} else if (act === "add_table") {{
			pushUndo();
			sl.elements.push({{ id: "tb_" + Date.now(), type: "table", x_pct: 10, y_pct: 28, w_pct: 80, h_pct: 36, rows: [["Başlık 1", "Başlık 2", "Başlık 3"], ["Veri 1", "Veri 2", "Veri 3"], ["Veri 4", "Veri 5", "Veri 6"]] }});
			selElIdx = sl.elements.length - 1; renderAll();
		}} else if (act === "add_img_btn") {{
			root.querySelector("[data-pp-img-inp]").click();
		}} else if (act === "del_el" && selElIdx !== null) {{
			pushUndo();
			sl.elements.splice(selElIdx, 1);
			selElIdx = null; renderAll();
		}} else if (act === "el_bold") mutateSelectedEl(function(e) {{ e.bold = !e.bold; }});
		else if (act === "el_italic") mutateSelectedEl(function(e) {{ e.italic = !e.italic; }});
		else if (act === "el_bullets") mutateSelectedEl(function(e) {{ e.bullets = !e.bullets; }});
		else if (act === "al_left") mutateSelectedEl(function(e) {{ e.align = "left"; }});
		else if (act === "al_center") mutateSelectedEl(function(e) {{ e.align = "center"; }});
		else if (act === "al_right") mutateSelectedEl(function(e) {{ e.align = "right"; }});
		else if (act === "present_fs") {{
			selElIdx = null; editingIdx = null; renderCanvas();
			if (canvas.requestFullscreen) canvas.requestFullscreen();
		}} else if (act === "save_over" || act === "save_copy" || act === "save_pdf") {{
			editingIdx = null;
			if (window.__revirFieldChange && syncKey) {{
				window.__revirFieldChange(syncKey, JSON.stringify({{
					op: act,
					copy_stem: copyStemInp ? copyStemInp.value : "",
					prs_model: prs
				}}));
			}}
		}}
	}});

	root.querySelector("[data-add-slide-tpl]").addEventListener("change", function(ev) {{
		var tpl = ev.target.value;
		if (!tpl) return;
		pushUndo();
		var elems = [];
		if (tpl === "title_only") {{
			elems.push({{ id: "e1", type: "text", x_pct: 10, y_pct: 34, w_pct: 80, h_pct: 22, text: "Slayt Başlığı", font_family: "Calibri", font_size: 34, bold: true, align: "center", color: "#0F172A" }});
		}} else if (tpl === "title_body") {{
			elems.push({{ id: "e1", type: "text", x_pct: 6, y_pct: 7, w_pct: 88, h_pct: 13, text: "Slayt Başlığı", font_family: "Calibri", font_size: 26, bold: true, align: "left", color: "#0F766E" }});
			elems.push({{ id: "e2", type: "text", x_pct: 7, y_pct: 24, w_pct: 86, h_pct: 62, text: "Birinci madde\nİkinci madde\nÜçüncü madde", font_family: "Calibri", font_size: 20, bold: false, align: "left", color: "#1E293B", bullets: true }});
		}} else if (tpl === "two_col") {{
			elems.push({{ id: "e1", type: "text", x_pct: 6, y_pct: 7, w_pct: 88, h_pct: 13, text: "Karşılaştırmalı Başlık", font_family: "Calibri", font_size: 26, bold: true, align: "left", color: "#0F766E" }});
			elems.push({{ id: "e2", type: "text", x_pct: 6, y_pct: 24, w_pct: 42, h_pct: 62, text: "Sol Sütun Maddesi 1\nSol Sütun Maddesi 2", font_family: "Calibri", font_size: 18, align: "left", color: "#1E293B", bullets: true }});
			elems.push({{ id: "e3", type: "text", x_pct: 52, y_pct: 24, w_pct: 42, h_pct: 62, text: "Sağ Sütun Maddesi 1\nSağ Sütun Maddesi 2", font_family: "Calibri", font_size: 18, align: "left", color: "#1E293B", bullets: true }});
		}}
		prs.slides.splice(prs.active_slide + 1, 0, {{ bg_color: "#FFFFFF", notes: "", elements: elems }});
		prs.active_slide++;
		selElIdx = null;
		ev.target.value = "";
		renderAll();
	}});

	root.querySelector("[data-pp-img-inp]").addEventListener("change", function(ev) {{
		var f = ev.target.files && ev.target.files[0];
		if (!f) return;
		var reader = new FileReader();
		reader.onload = function(re) {{
			var dataUrl = String(re.target.result || "");
			var parts = dataUrl.split(";base64,");
			if (parts.length === 2) {{
				pushUndo();
				curSlide().elements.push({{ id: "im_" + Date.now(), type: "image", mime: parts[0].replace("data:", ""), b64: parts[1], x_pct: 25, y_pct: 22, w_pct: 38, h_pct: 45 }});
				selElIdx = curSlide().elements.length - 1;
				renderAll();
			}}
		}};
		reader.readAsDataURL(f);
		ev.target.value = "";
	}});

	var sigSel = root.querySelector("[data-pp-sig]");
	if (sigSel) {{
		sigSel.addEventListener("change", function(ev) {{
			var v = ev.target.value;
			if (v === "") return;
			var s = cfg.signatures[parseInt(v, 10)];
			if (s) {{
				pushUndo();
				curSlide().elements.push({{ id: "sig_" + Date.now(), type: "image", mime: "image/png", b64: s.b64, x_pct: 64, y_pct: 74, w_pct: 26, h_pct: 18 }});
				selElIdx = curSlide().elements.length - 1;
				renderAll();
			}}
			ev.target.value = "";
		}});
	}}

	root.querySelector("[data-el-ff]").addEventListener("change", function(ev) {{ mutateSelectedEl(function(e) {{ e.font_family = ev.target.value; }}); }});
	root.querySelector("[data-el-fs]").addEventListener("change", function(ev) {{ mutateSelectedEl(function(e) {{ e.font_size = parseInt(ev.target.value, 10) || 18; }}); }});
	root.querySelector("[data-el-fg]").addEventListener("input", function(ev) {{ mutateSelectedEl(function(e) {{ e.color = ev.target.value; }}); }});
	root.querySelector("[data-el-bg]").addEventListener("input", function(ev) {{ mutateSelectedEl(function(e) {{ e.bg_color = ev.target.value; e.type = "shape"; }}); }});
	root.querySelector("[data-slide-bg]").addEventListener("input", function(ev) {{ curSlide().bg_color = ev.target.value; renderAll(); }});
	root.querySelector("[data-pp-aspect]").addEventListener("change", function(ev) {{ prs.aspect = ev.target.value; renderAll(); }});

	document.addEventListener("keydown", function(ev) {{
		if (document.fullscreenElement === canvas) {{
			if (ev.key === "ArrowRight" || ev.key === " ") {{
				ev.preventDefault();
				prs.active_slide = Math.min(prs.slides.length - 1, prs.active_slide + 1);
				renderAll();
			}} else if (ev.key === "ArrowLeft") {{
				ev.preventDefault();
				prs.active_slide = Math.max(0, prs.active_slide - 1);
				renderAll();
			}}
		}}
	}});

	renderAll();
}})();
</script>"""
	return markup, script


# ==============================================================================
# 8. AŞAMA 5 — GELİŞMİŞ PDF TAM GÖRÜNTÜLEYİCİ, MEVCUT METİN DÜZENLEME,
#              İŞARETLEME, CANLI ISLAK İMZA ÇİZİMİ VE SAYFA YÖNETİMİ
# ==============================================================================

def render_pdf_full_viewer_html(file_path: Path, *, max_pages: int = 120) -> str:
	"""
	8 sayfa sınırını kaldıran; sol sayfa küçük resimleri (thumbnail sidebar), sayfa atlama,
	%50 - %250 yakınlaştırma (zoom), PDF içi Türkçe metin arama ve sayfa metni kopyalama
	özelliklerine sahip tam özellikli çevrimdışı PDF görüntüleyici HTML'i üretir.
	"""
	import pymupdf

	doc = pymupdf.open(file_path)
	try:
		total_pages = len(doc)
		render_cnt = min(total_pages, max_pages)
		# Çok sayfalı büyük belgelerde bellek dostu adaptif DPI
		dpi = 125 if render_cnt <= 20 else (105 if render_cnt <= 50 else 88)

		pages_payload: list[dict[str, Any]] = []
		for idx in range(render_cnt):
			pg = doc[idx]
			pix = pg.get_pixmap(dpi=dpi)
			b64_img = _base64.b64encode(pix.tobytes("png")).decode("ascii")
			pg_txt = pg.get_text("text") or ""
			pages_payload.append({
				"num": idx + 1,
				"img": b64_img,
				"text": pg_txt,
			})
	finally:
		doc.close()

	data_json = json.dumps(
		{"total": total_pages, "rendered": len(pages_payload), "pages": pages_payload},
		ensure_ascii=False,
	).replace("</", "<\\/")

	return f"""<!DOCTYPE html>
<html lang="tr">
<head>
<meta charset="utf-8">
<style>
* {{ box-sizing: border-box; }}
body {{ margin: 0; background: #1e293b; color: #f8fafc; font-family: -apple-system, "Segoe UI", Arial, sans-serif; height: 100vh; display: flex; flex-direction: column; overflow: hidden; }}
.toolbar {{
	background: #0f172a; border-bottom: 1px solid #334155; padding: 7px 12px;
	display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-wrap: wrap;
}}
.t-grp {{ display: inline-flex; align-items: center; gap: 5px; }}
.btn {{
	background: #334155; color: #f8fafc; border: 1px solid #475569; border-radius: 5px;
	height: 29px; padding: 0 9px; font-size: 12px; font-weight: 700; cursor: pointer;
}}
.btn:hover {{ background: #475569; }}
.btn.teal {{ background: #0f766e; border-color: #115e59; }}
.inp {{
	height: 29px; border: 1px solid #475569; border-radius: 5px; background: #1e293b;
	color: #ffffff; padding: 0 8px; font-size: 12px;
}}
.main {{ flex: 1; display: flex; overflow: hidden; }}
.sidebar {{
	width: 156px; min-width: 156px; background: #0f172a; border-right: 1px solid #334155;
	overflow-y: auto; padding: 8px; display: flex; flex-direction: column; gap: 8px;
}}
.sidebar.hidden {{ display: none; }}
.thumb {{
	background: #1e293b; border: 2px solid #334155; border-radius: 6px; padding: 4px;
	cursor: pointer; text-align: center;
}}
.thumb.active {{ border-color: #14b8a6; background: #134e4a; }}
.thumb.hit {{ border-color: #f59e0b; box-shadow: 0 0 0 2px rgba(245,158,11,0.35); }}
.thumb img {{ width: 100%; border-radius: 3px; display: block; background: #ffffff; }}
.thumb span {{ font-size: 11px; font-weight: 700; color: #cbd5e1; display: block; margin-top: 3px; }}
.viewer {{
	flex: 1; overflow: auto; padding: 18px; display: flex; flex-direction: column;
	align-items: center; gap: 18px; background: #334155;
}}
.page-card {{
	background: #ffffff; box-shadow: 0 12px 32px rgba(0,0,0,0.42); border-radius: 3px;
	position: relative; transition: width 0.12s ease;
}}
.page-card img {{ width: 100%; height: auto; display: block; }}
.page-badge {{
	position: absolute; top: 8px; right: 8px; background: rgba(15,23,42,0.78);
	color: #ffffff; font-size: 11px; font-weight: 700; padding: 2px 8px; border-radius: 999px;
}}
.text-drawer {{
	display: none; background: #0f172a; border-top: 1px solid #334155; padding: 10px 14px;
	max-height: 170px; overflow-y: auto; font-size: 12px; color: #e2e8f0; white-space: pre-wrap;
}}
.text-drawer.open {{ display: block; }}
</style>
</head>
<body>
<div class="toolbar">
	<div class="t-grp">
		<button class="btn" onclick="toggleSb()" title="Küçük Resim Kenar Çubuğunu Aç/Kapat">📑 Sayfalar</button>
		<button class="btn" onclick="jumpDelta(-1)">◀</button>
		<input id="pgInp" type="number" class="inp" style="width:58px;text-align:center;" min="1" value="1" onchange="jumpTo(parseInt(this.value,10))"/>
		<span id="pgTotal" style="font-size:12px;font-weight:700;color:#cbd5e1;">/ 1</span>
		<button class="btn" onclick="jumpDelta(1)">▶</button>
	</div>
	<div class="t-grp">
		<button class="btn" onclick="stepZoom(-25)">🔍-</button>
		<select id="zoomSel" class="inp" onchange="setZoom(parseInt(this.value,10))">
			<option value="50">%50</option>
			<option value="75">%75</option>
			<option value="100" selected>%100</option>
			<option value="125">%125</option>
			<option value="150">%150</option>
			<option value="200">%200</option>
			<option value="250">%250</option>
		</select>
		<button class="btn" onclick="stepZoom(25)">🔍+</button>
	</div>
	<div class="t-grp">
		<input id="searchInp" type="text" class="inp" style="width:165px;" placeholder="🔍 PDF metninde ara..." oninput="runSearch()"/>
		<span id="searchStat" style="font-size:11.5px;color:#fbbf24;font-weight:700;"></span>
		<button class="btn teal" onclick="copyPageText()" title="Aktif sayfadaki seçilebilir metni göster ve panoya kopyala">📋 Metin Seç / Kopyala</button>
	</div>
</div>
<div class="main">
	<div id="sb" class="sidebar"></div>
	<div id="viewer" class="viewer"></div>
</div>
<div id="txtDrawer" class="text-drawer"></div>
<script>
var pdfData = {data_json};
var curPage = 1;
var zoomPct = 100;
var baseWidth = 760;

var sb = document.getElementById("sb");
var viewer = document.getElementById("viewer");
document.getElementById("pgTotal").textContent = "/ " + pdfData.total;
document.getElementById("pgInp").max = String(pdfData.rendered);

function initViewer() {{
	var sbHtml = [], vwHtml = [];
	pdfData.pages.forEach(function(p) {{
		sbHtml.push('<div class="thumb' + (p.num===1?' active':'') + '" id="th-' + p.num + '" onclick="jumpTo(' + p.num + ')"><img src="data:image/png;base64,' + p.img + '" loading="lazy"/><span>Sayfa ' + p.num + '</span></div>');
		vwHtml.push('<div class="page-card" id="pg-' + p.num + '" data-pnum="' + p.num + '" style="width:' + baseWidth + 'px;"><span class="page-badge">Sayfa ' + p.num + ' / ' + pdfData.total + '</span><img src="data:image/png;base64,' + p.img + '"/></div>');
	}});
	sb.innerHTML = sbHtml.join("");
	viewer.innerHTML = vwHtml.join("");
}}

function setActivePageUI(n) {{
	curPage = Math.max(1, Math.min(pdfData.rendered, n));
	document.getElementById("pgInp").value = String(curPage);
	sb.querySelectorAll(".thumb").forEach(function(t, idx) {{ t.classList.toggle("active", idx + 1 === curPage); }});
	var dr = document.getElementById("txtDrawer");
	if (dr.classList.contains("open")) showDrawerText();
}}

function jumpTo(n) {{
	if (!n || isNaN(n)) return;
	setActivePageUI(n);
	var el = document.getElementById("pg-" + curPage);
	if (el) el.scrollIntoView({{ behavior: "smooth", block: "start" }});
}}

function jumpDelta(d) {{ jumpTo(curPage + d); }}
function toggleSb() {{ sb.classList.toggle("hidden"); }}

function setZoom(pct) {{
	zoomPct = Math.max(50, Math.min(250, pct));
	document.getElementById("zoomSel").value = String(zoomPct);
	var w = Math.round(baseWidth * zoomPct / 100);
	viewer.querySelectorAll(".page-card").forEach(function(c) {{ c.style.width = w + "px"; }});
}}

function stepZoom(delta) {{
	var steps = [50, 75, 100, 125, 150, 200, 250];
	var next = zoomPct + delta;
	var best = steps.reduce(function(a, b) {{ return Math.abs(b - next) < Math.abs(a - next) ? b : a; }});
	setZoom(best);
}}

function runSearch() {{
	var q = (document.getElementById("searchInp").value || "").trim().toLowerCase();
	var hits = [];
	pdfData.pages.forEach(function(p) {{
		var th = document.getElementById("th-" + p.num);
		var matched = q.length >= 2 && (p.text || "").toLowerCase().indexOf(q) >= 0;
		if (th) th.classList.toggle("hit", matched);
		if (matched) hits.push(p.num);
	}});
	var st = document.getElementById("searchStat");
	if (!q || q.length < 2) {{ st.textContent = ""; return; }}
	st.textContent = hits.length ? (hits.length + " sayfada bulundu") : "Sonuç yok";
	if (hits.length && hits.indexOf(curPage) < 0) jumpTo(hits[0]);
}}

function showDrawerText() {{
	var dr = document.getElementById("txtDrawer");
	var p = pdfData.pages[curPage - 1];
	dr.textContent = (p && p.text && p.text.trim()) ? ("📄 Sayfa " + curPage + " Metni (Seçip Kopyalayabilirsiniz):\\n" + p.text.trim()) : "Bu sayfada seçilebilir metin katmanı bulunamadı (taranmış görsel PDF).";
}}

function copyPageText() {{
	var dr = document.getElementById("txtDrawer");
	dr.classList.toggle("open");
	if (dr.classList.contains("open")) {{
		showDrawerText();
		var p = pdfData.pages[curPage - 1];
		if (p && p.text && navigator.clipboard) {{
			try {{ navigator.clipboard.writeText(p.text); }} catch (_e) {{}}
		}}
	}}
}}

viewer.addEventListener("scroll", function() {{
	var vr = viewer.getBoundingClientRect();
	var mid = vr.top + vr.height * 0.35;
	viewer.querySelectorAll(".page-card").forEach(function(c) {{
		var r = c.getBoundingClientRect();
		if (r.top <= mid && r.bottom >= mid) {{
			var n = parseInt(c.dataset.pnum, 10);
			if (n !== curPage) setActivePageUI(n);
		}}
	}});
}});

initViewer();
</script>
</body>
</html>"""


def scan_pdf_existing_text_lines(pdf_path: Path, page_idx: int = 0) -> list[dict[str, Any]]:
	"""
	PDF sayfasındaki mevcut metin satırlarını koordinatları (`x0, y0, x1, y1`), yazı boyutu,
	kalın/italik durumu ve orijinal rengiyle birlikte tarar (Acrobat 'Metni Düzenle' modu için).
	"""
	import pymupdf

	doc = pymupdf.open(pdf_path)
	lines_out: list[dict[str, Any]] = []
	try:
		if page_idx < 0 or page_idx >= len(doc):
			return []
		page = doc[page_idx]
		d = page.get_text("dict") or {}
		for blk in (d.get("blocks") or []):
			if blk.get("type") != 0:
				continue
			for ln in (blk.get("lines") or []):
				spans = ln.get("spans") or []
				if not spans:
					continue
				txt = "".join(str(sp.get("text") or "") for sp in spans).replace("\xa0", " ").strip()
				if not txt:
					continue
				bbox = ln.get("bbox") or spans[0].get("bbox")
				sp0 = spans[0]
				fs = round(float(sp0.get("size") or 11.0), 1)
				fn_raw = str(sp0.get("font") or "").lower()
				is_b = ("bold" in fn_raw or "black" in fn_raw or "medi" in fn_raw)
				is_i = ("italic" in fn_raw or "oblique" in fn_raw)
				fam = "times" if ("times" in fn_raw or "serif" in fn_raw) else ("courier" if ("cour" in fn_raw or "mono" in fn_raw) else "arial")
				col_int = int(sp0.get("color") or 0)
				r_c = (col_int >> 16) & 255
				g_c = (col_int >> 8) & 255
				b_c = col_int & 255
				hex_c = f"#{r_c:02X}{g_c:02X}{b_c:02X}"
				lines_out.append({
					"id": f"ln_{page_idx}_{len(lines_out) + 1}",
					"page": page_idx,
					"orig_text": txt,
					"new_text": txt,
					"x0": round(float(bbox[0]), 1),
					"y0": round(float(bbox[1]), 1),
					"x1": round(float(bbox[2]), 1),
					"y1": round(float(bbox[3]), 1),
					"font_size": max(6.5, min(48.0, fs)),
					"font_family": fam,
					"bold": is_b,
					"italic": is_i,
					"color_hex": hex_c,
				})
		return lines_out[:160]
	finally:
		doc.close()


def apply_pdf_inplace_text_edits(
	src_pdf_path: Path,
	dest_pdf_path: Path,
	edits: list[dict[str, Any]],
	unicode_font_finder: Callable[..., str | None] | None = None,
) -> int:
	"""
	Kullanıcının değiştirdiği mevcut PDF metin satırlarını `PyMuPDF` Redaction ile arka plan görsellerine
	zarar vermeden temizler ve aynı koordinata eşleşen Türkçe Unicode TTF font/punto/renk ile vektörel yazar.
	"""
	import pymupdf

	if not edits:
		return 0
	if unicode_font_finder is None:
		import document_studio as _ds
		unicode_font_finder = _ds.find_unicode_ttf_font

	if dest_pdf_path.exists():
		create_document_version_backup(dest_pdf_path, reason="save")

	raw_bytes = src_pdf_path.read_bytes()
	doc = pymupdf.open(stream=raw_bytes, filetype="pdf")
	applied = 0
	try:
		by_page: dict[int, list[dict[str, Any]]] = {}
		for ed in edits:
			if str(ed.get("new_text") or "") != str(ed.get("orig_text") or ""):
				by_page.setdefault(int(ed.get("page") or 0), []).append(ed)

		for pg_idx, pg_edits in by_page.items():
			if not (0 <= pg_idx < len(doc)):
				continue
			page = doc[pg_idx]
			for ed in pg_edits:
				rect = pymupdf.Rect(float(ed["x0"]) - 0.8, float(ed["y0"]) - 0.8, float(ed["x1"]) + 1.5, float(ed["y1"]) + 1.0)
				page.add_redact_annot(rect, fill=(1, 1, 1))
			# Arka plan görsellerini koruyarak yalnızca metni temizle
			img_none = getattr(pymupdf, "PDF_REDACT_IMAGE_NONE", 0)
			page.apply_redactions(images=img_none)

			font_cache: dict[str, str] = {}
			for ed in pg_edits:
				new_txt = str(ed.get("new_text") or "").strip()
				if not new_txt:
					applied += 1
					continue
				fam = str(ed.get("font_family") or "arial")
				is_b = bool(ed.get("bold"))
				is_i = bool(ed.get("italic"))
				fk = f"{fam}_{int(is_b)}_{int(is_i)}"
				if fk not in font_cache:
					fp = unicode_font_finder(family=fam, bold=is_b, italic=is_i)
					fn = "helv"
					if fp:
						try:
							fn = f"redf_{len(font_cache)}"
							page.insert_font(fontname=fn, fontfile=fp)
						except Exception:
							fn = "helv"
					font_cache[fk] = fn
				fn_use = font_cache[fk]
				fs = float(ed.get("font_size") or 11.0)
				col_rgb = _hex_to_pdf_rgb01(str(ed.get("color_hex") or "#0F172A"), (0.06, 0.09, 0.16))

				# Yeni metin eskisinden daha uzunsa sağa doğru sayfa kenarına kadar genişleme payı ver
				orig_w = max(30.0, float(ed["x1"]) - float(ed["x0"]))
				max_x1 = min(float(page.rect.width) - 12.0, max(float(ed["x1"]) + 14.0, float(ed["x0"]) + orig_w * 2.2))
				write_rect = pymupdf.Rect(float(ed["x0"]), float(ed["y0"]) - 1.5, max_x1, float(ed["y1"]) + fs * 0.65)
				placed = False
				cur_fs = fs
				for _ in range(5):
					if page.insert_textbox(write_rect, new_txt, fontsize=cur_fs, fontname=fn_use, color=col_rgb) >= 0:
						placed = True
						break
					cur_fs = max(6.5, cur_fs - 1.0)
				if not placed:
					baseline_y = float(ed["y1"]) - max(1.5, fs * 0.16)
					page.insert_text((float(ed["x0"]), baseline_y), new_txt, fontsize=cur_fs, fontname=fn_use, color=col_rgb)
				applied += 1

		dest_pdf_path.write_bytes(doc.tobytes(garbage=3, deflate=True))
		return applied
	finally:
		doc.close()


def apply_pdf_markup_annotation(
	src_pdf_path: Path,
	dest_pdf_path: Path,
	*,
	page_idx: int,
	annot_kind: str,
	rect_tuple: tuple[float, float, float, float],
	color_hex: str = "#FEF08A",
	note_text: str = "",
	unicode_font_finder: Callable[..., str | None] | None = None,
) -> bool:
	"""
	PDF sayfasına Fosforlu Vurgulama (`highlight`), Alt Çizgi (`underline`), Dikdörtgen Kutu (`rect`),
	Ok İşareti (`arrow`) veya Yapışkan Açıklama Kutusu (`sticky_note`) işler.
	"""
	import pymupdf

	if dest_pdf_path.exists():
		create_document_version_backup(dest_pdf_path, reason="save")

	raw_bytes = src_pdf_path.read_bytes()
	doc = pymupdf.open(stream=raw_bytes, filetype="pdf")
	try:
		if not (0 <= page_idx < len(doc)):
			return False
		page = doc[page_idx]
		x0, y0, x1, y1 = (float(v) for v in rect_tuple)
		rect = pymupdf.Rect(min(x0, x1), min(y0, y1), max(x0, x1), max(y0, y1))
		rgb = _hex_to_pdf_rgb01(color_hex, (0.98, 0.88, 0.25))

		if annot_kind == "highlight":
			sh = page.new_shape()
			sh.draw_rect(rect)
			sh.finish(color=None, fill=rgb, fill_opacity=0.38)
			sh.commit()
		elif annot_kind == "underline":
			sh = page.new_shape()
			sh.draw_line((rect.x0, rect.y1), (rect.x1, rect.y1))
			sh.finish(color=rgb, width=2.0)
			sh.commit()
		elif annot_kind == "rect":
			sh = page.new_shape()
			sh.draw_rect(rect)
			sh.finish(color=rgb, fill=None, width=1.8)
			sh.commit()
		elif annot_kind == "arrow":
			sh = page.new_shape()
			p_start = pymupdf.Point(rect.x0, (rect.y0 + rect.y1) / 2.0)
			p_end = pymupdf.Point(rect.x1, (rect.y0 + rect.y1) / 2.0)
			sh.draw_line(p_start, p_end)
			sh.draw_line(pymupdf.Point(p_end.x - 8, p_end.y - 5), p_end)
			sh.draw_line(pymupdf.Point(p_end.x - 8, p_end.y + 5), p_end)
			sh.finish(color=rgb, width=2.2)
			sh.commit()
		elif annot_kind == "sticky_note":
			sh = page.new_shape()
			sh.draw_rect(rect)
			sh.finish(color=(0.85, 0.59, 0.02), fill=(1.0, 0.98, 0.82), fill_opacity=0.95, width=1.2)
			sh.commit()
			if note_text.strip():
				if unicode_font_finder is None:
					import document_studio as _ds
					unicode_font_finder = _ds.find_unicode_ttf_font
				fp = unicode_font_finder(family="arial", bold=False, italic=False)
				fn = "helv"
				if fp:
					try:
						page.insert_font(fontname="notef", fontfile=fp)
						fn = "notef"
					except Exception:
						fn = "helv"
				page.insert_textbox(rect + (5, 4, -5, -4), note_text.strip(), fontsize=9.5, fontname=fn, color=(0.12, 0.16, 0.23))

		dest_pdf_path.write_bytes(doc.tobytes(garbage=3, deflate=True))
		return True
	finally:
		doc.close()


def _parse_page_range_spec(spec_str: str, total_pages: int) -> list[int]:
	"""`'1-3, 5'` biçimindeki sayfa aralığı dizgesini 0-tabanlı geçerli sayfa indeks listesine çevirir."""
	out: list[int] = []
	for part in str(spec_str or "").split(","):
		p = part.strip()
		if not p:
			continue
		if "-" in p:
			a_s, b_s = p.split("-", 1)
			if a_s.strip().isdigit() and b_s.strip().isdigit():
				a, b = int(a_s.strip()), int(b_s.strip())
				step = 1 if b >= a else -1
				for num in range(a, b + step, step):
					if 1 <= num <= total_pages and (num - 1) not in out:
						out.append(num - 1)
		elif p.isdigit():
			num = int(p)
			if 1 <= num <= total_pages and (num - 1) not in out:
				out.append(num - 1)
	return out


def manipulate_pdf_pages(
	src_pdf_path: Path,
	dest_pdf_path: Path,
	*,
	operation: str,
	page_idx: int = 0,
	rotate_deg: int = 90,
	order_spec: str = "",
	extract_spec: str = "",
	merge_pdf_path: Path | None = None,
) -> tuple[bool, str]:
	"""
	PDF Sayfa Yönetimi:
	- `rotate`: Seçili sayfayı 90° / -90° / 180° döndürür
	- `delete`: Seçili sayfayı siler
	- `move_prev` / `move_next`: Seçili sayfanın sırasını değiştirir
	- `reorder`: Özel sayfa sırası (`1,3,2...`) uygular
	- `merge`: Başka bir PDF dosyasını mevcut PDF'in sonuna birleştirir
	- `extract`: Seçili sayfa aralığını (`1-3, 5`) yeni PDF olarak ayıklar
	"""
	import pymupdf

	if dest_pdf_path.exists():
		create_document_version_backup(dest_pdf_path, reason="page_ops")

	raw_bytes = src_pdf_path.read_bytes()
	doc = pymupdf.open(stream=raw_bytes, filetype="pdf")
	try:
		n = len(doc)
		if n == 0:
			return False, "PDF dosyasında sayfa bulunamadı."

		if operation == "rotate":
			if not (0 <= page_idx < n):
				return False, "Geçersiz sayfa numarası."
			pg = doc[page_idx]
			pg.set_rotation((int(pg.rotation or 0) + int(rotate_deg)) % 360)
			dest_pdf_path.write_bytes(doc.tobytes(garbage=3, deflate=True))
			return True, f"🔄 Sayfa {page_idx + 1} döndürüldü ({rotate_deg:+d}°)."

		if operation == "delete":
			if n <= 1:
				return False, "Tek sayfalı PDF'in son sayfası silinemez."
			if not (0 <= page_idx < n):
				return False, "Geçersiz sayfa numarası."
			doc.delete_page(page_idx)
			dest_pdf_path.write_bytes(doc.tobytes(garbage=3, deflate=True))
			return True, f"🗑️ Sayfa {page_idx + 1} silindi (Kalan: {len(doc)} sayfa)."

		if operation in ("move_prev", "move_next"):
			target_idx = page_idx - 1 if operation == "move_prev" else page_idx + 1
			if not (0 <= page_idx < n and 0 <= target_idx < n):
				return False, "Sayfa zaten ilk veya son sırada."
			order = list(range(n))
			order[page_idx], order[target_idx] = order[target_idx], order[page_idx]
			doc.select(order)
			dest_pdf_path.write_bytes(doc.tobytes(garbage=3, deflate=True))
			return True, f"↕️ Sayfa sırası güncellendi (Sayfa {page_idx + 1} ↔ Sayfa {target_idx + 1})."

		if operation == "reorder":
			idxs = _parse_page_range_spec(order_spec, n)
			if not idxs:
				return False, "Geçerli bir sayfa sırası girilmedi (Örn: 2, 1, 3)."
			doc.select(idxs)
			dest_pdf_path.write_bytes(doc.tobytes(garbage=3, deflate=True))
			return True, f"✅ Yeni sayfa sıralaması uygulandı ({len(idxs)} sayfa)."

		if operation == "merge":
			if merge_pdf_path is None or not merge_pdf_path.exists():
				return False, "Birleştirilecek ikinci PDF dosyası bulunamadı."
			other = pymupdf.open(merge_pdf_path)
			try:
				added_n = len(other)
				doc.insert_pdf(other)
			finally:
				other.close()
			dest_pdf_path.write_bytes(doc.tobytes(garbage=3, deflate=True))
			return True, f"📎 `{merge_pdf_path.name}` ({added_n} sayfa) mevcut PDF'in sonuna birleştirildi (Toplam: {len(doc)} sayfa)."

		if operation == "extract":
			idxs = _parse_page_range_spec(extract_spec, n)
			if not idxs:
				return False, "Ayıklanacak geçerli sayfa aralığı girilmedi (Örn: 1-2, 4)."
			doc.select(idxs)
			dest_pdf_path.write_bytes(doc.tobytes(garbage=3, deflate=True))
			return True, f"📑 Seçilen {len(idxs)} sayfa `{dest_pdf_path.name}` olarak Evrak Deposuna kaydedildi."

		return False, f"Bilinmeyen sayfa işlemi: {operation}"
	finally:
		doc.close()


def build_wet_signature_pad_widget(*, widget_id: str, sync_key: str) -> tuple[str, str]:
	"""
	Fare, dokunmatik yüzey (touchpad) veya kalem ile canlı ıslak imza çizip şeffaf PNG olarak
	hem doğrudan PDF sayfasına basmayı hem de Kurum İmza Kütüphanesine kaydetmeyi sağlayan bileşen.
	"""
	esc_id = html.escape(widget_id, quote=True)
	esc_sync = html.escape(sync_key, quote=True)
	markup = f"""
<style>
.revir-field:has(input[data-key="{esc_sync}"]) {{ display: none !important; }}
.rx-sigpad-wrap {{
	border: 1px solid #cbd5e1; border-radius: 8px; padding: 8px; background: #f8fafc;
}}
.rx-sigpad-canvas {{
	width: 100%; height: 135px; background: #ffffff;
	border: 1.5px dashed #94a3b8; border-radius: 6px;
	cursor: crosshair; touch-action: none; display: block;
}}
</style>
<div id="{esc_id}" class="rx-sigpad-wrap" data-sync-key="{esc_sync}">
	<div style="display:flex;justify-content:space-between;align-items:center;gap:6px;margin-bottom:6px;flex-wrap:wrap;">
		<span style="font-size:12px;font-weight:700;color:#1e293b;">✍️ Fare / Kalem ile Canlı Islak İmza Çiz:</span>
		<div style="display:flex;align-items:center;gap:6px;">
			<select data-pen-color style="height:25px;font-size:11.5px;border:1px solid #cbd5e1;border-radius:4px;">
				<option value="#0f3073">🔵 Lacivert Kalem</option>
				<option value="#141414">⚫ Siyah Kalem</option>
				<option value="#b81c1c">🔴 Kırmızı Kalem</option>
			</select>
			<select data-pen-width style="height:25px;font-size:11.5px;border:1px solid #cbd5e1;border-radius:4px;">
				<option value="2.2">İnce Uç</option>
				<option value="3.2" selected>Normal Uç</option>
				<option value="4.6">Kalın Uç</option>
			</select>
			<button type="button" class="revir-btn revir-btn-secondary" data-sig-clear style="padding:2px 8px;font-size:11.5px;">🧹 Temizle</button>
		</div>
	</div>
	<canvas class="rx-sigpad-canvas" width="520" height="160" data-sig-cv></canvas>
	<div style="display:flex;gap:6px;margin-top:7px;align-items:center;flex-wrap:wrap;">
		<input type="text" data-sig-name value="Canlı Islak İmza" placeholder="İmza Adı" style="flex:1;min-width:110px;height:29px;border:1px solid #cbd5e1;border-radius:5px;padding:0 8px;font-size:12px;"/>
		<button type="button" class="revir-btn revir-btn-primary" data-sig-stamp="page" style="padding:4px 10px;font-size:12px;">🖋️ A4 Sayfaya Bas</button>
		<button type="button" class="revir-btn revir-btn-secondary" data-sig-stamp="save_and_page" style="padding:4px 10px;font-size:12px;">💾 Kütüphaneye Kaydet &amp; Bas</button>
	</div>
</div>
"""
	script = f"""<script>
(function() {{
	var root = document.getElementById({json.dumps(widget_id)});
	if (!root || root.dataset.sigBound === "1") return;
	root.dataset.sigBound = "1";
	var cv = root.querySelector("[data-sig-cv]");
	var ctx = cv.getContext("2d");
	var syncKey = root.dataset.syncKey;
	var drawing = false, hasInk = false, lastX = 0, lastY = 0;

	function pt(ev) {{
		var r = cv.getBoundingClientRect();
		var cx = ev.touches && ev.touches[0] ? ev.touches[0].clientX : ev.clientX;
		var cy = ev.touches && ev.touches[0] ? ev.touches[0].clientY : ev.clientY;
		return {{ x: (cx - r.left) * (cv.width / Math.max(1, r.width)), y: (cy - r.top) * (cv.height / Math.max(1, r.height)) }};
	}}

	function startDraw(ev) {{
		ev.preventDefault();
		drawing = true; hasInk = true;
		var p = pt(ev); lastX = p.x; lastY = p.y;
	}}
	function moveDraw(ev) {{
		if (!drawing) return;
		ev.preventDefault();
		var p = pt(ev);
		ctx.strokeStyle = root.querySelector("[data-pen-color]").value;
		ctx.lineWidth = parseFloat(root.querySelector("[data-pen-width]").value) || 3.0;
		ctx.lineCap = "round";
		ctx.lineJoin = "round";
		ctx.beginPath();
		ctx.moveTo(lastX, lastY);
		ctx.lineTo(p.x, p.y);
		ctx.stroke();
		lastX = p.x; lastY = p.y;
	}}
	function endDraw() {{ drawing = false; }}

	cv.addEventListener("mousedown", startDraw);
	cv.addEventListener("mousemove", moveDraw);
	window.addEventListener("mouseup", endDraw);
	cv.addEventListener("touchstart", startDraw, {{ passive: false }});
	cv.addEventListener("touchmove", moveDraw, {{ passive: false }});
	window.addEventListener("touchend", endDraw);

	root.querySelector("[data-sig-clear]").addEventListener("click", function() {{
		ctx.clearRect(0, 0, cv.width, cv.height);
		hasInk = false;
	}});

	root.querySelectorAll("[data-sig-stamp]").forEach(function(btn) {{
		btn.addEventListener("click", function() {{
			if (!hasInk) {{ window.alert("Lütfen önce kutu içine imzanızı çizin."); return; }}
			var dataUrl = cv.toDataURL("image/png");
			var b64 = dataUrl.split(";base64,")[1] || "";
			if (b64 && window.__revirFieldChange && syncKey) {{
				window.__revirFieldChange(syncKey, JSON.stringify({{
					mode: btn.dataset.sigStamp,
					label: root.querySelector("[data-sig-name]").value || "Islak İmza",
					b64: b64
				}}));
			}}
		}});
	}});
}})();
</script>"""
	return markup, script


# ==============================================================================
# 9. AŞAMA 6 — ESKİ OFFICE FORMATLARI (.DOC, .XLS, .PPT) DÖNÜŞTÜRME KATMANI
# ==============================================================================

def _parse_html_or_tsv_rows(raw_text: str) -> list[list[str]]:
	"""e-Okul / MEBBİS tarafından `.xls` uzantısıyla dışa aktarılan HTML `<table>` veya TSV metinlerini ayrıştırır."""
	s = raw_text.strip()
	if "<table" in s.lower() or "<tr" in s.lower():
		parser = _DocxRichHTMLTreeBuilder()
		parser.feed(s)
		rows_out: list[list[str]] = []

		def _collect_text(nd: Any) -> str:
			if isinstance(nd, str):
				return nd
			return "".join(_collect_text(c) for c in nd.children)

		def _walk(nd: _DocxRichDOMNode) -> None:
			if nd.tag == "tr":
				r_cells = [
					_re.sub(r"\s+", " ", _collect_text(c)).strip()
					for c in nd.children
					if isinstance(c, _DocxRichDOMNode) and c.tag in ("td", "th")
				]
				if any(r_cells):
					rows_out.append(r_cells)
				return
			for ch in nd.children:
				if isinstance(ch, _DocxRichDOMNode):
					_walk(ch)

		_walk(parser.root)
		if rows_out:
			return rows_out

	lines = [ln for ln in s.splitlines() if ln.strip()]
	sep = "\t" if any("\t" in ln for ln in lines[:10]) else (";" if any(";" in ln for ln in lines[:10]) else ",")
	return [[c.strip().strip('"') for c in ln.split(sep)] for ln in lines]


def _strip_basic_rtf(rtf_text: str) -> str:
	"""Basit RTF belgelerinden düz Türkçe paragraf metnini ayıklar."""
	s = rtf_text
	s = _re.sub(r"\\par[d]?\b", "\n", s)
	s = _re.sub(r"\\'([0-9a-fA-F]{2})", lambda m: bytes.fromhex(m.group(1)).decode("cp1254", errors="replace"), s)
	s = _re.sub(r"\\[a-zA-Z]+-?\d*\s?", "", s)
	s = s.replace("{", "").replace("}", "")
	lines = [ln.strip() for ln in s.splitlines() if ln.strip()]
	return "\n".join(lines)


def _try_windows_com_office_convert(src_path: Path, dest_path: Path, ext: str) -> tuple[bool, str]:
	"""Windows'ta yerel Microsoft Office (Word / Excel / PowerPoint) kuruluysa COM otomasyonu ile sessiz dönüştürür."""
	if sys.platform != "win32":
		return False, "Windows dışı platform"

	src_s = str(src_path.resolve()).replace("'", "''")
	dst_s = str(dest_path.resolve()).replace("'", "''")

	if ext == ".doc":
		ps_script = (
			"$ErrorActionPreference='Stop'; $app=$null; $doc=$null; "
			"try { $app=New-Object -ComObject Word.Application; $app.Visible=$false; $app.DisplayAlerts=0; "
			f"$doc=$app.Documents.Open('{src_s}', $false, $true); $doc.SaveAs2('{dst_s}', 16); $doc.Close($false); "
			"} finally { if ($app -ne $null) { $app.Quit() } }"
		)
	elif ext == ".xls":
		ps_script = (
			"$ErrorActionPreference='Stop'; $app=$null; $wb=$null; "
			"try { $app=New-Object -ComObject Excel.Application; $app.Visible=$false; $app.DisplayAlerts=$false; "
			f"$wb=$app.Workbooks.Open('{src_s}', 0, $true); $wb.SaveAs('{dst_s}', 51); $wb.Close($false); "
			"} finally { if ($app -ne $null) { $app.Quit() } }"
		)
	elif ext == ".ppt":
		ps_script = (
			"$ErrorActionPreference='Stop'; $app=$null; $prs=$null; "
			"try { $app=New-Object -ComObject PowerPoint.Application; "
			f"$prs=$app.Presentations.Open('{src_s}', -1, 0, 0); $prs.SaveAs('{dst_s}', 24); $prs.Close(); "
			"} finally { if ($app -ne $null) { $app.Quit() } }"
		)
	else:
		return False, "Desteklenmeyen uzantı"

	try:
		proc = subprocess.run(
			["powershell", "-NoProfile", "-NonInteractive", "-Command", ps_script],
			capture_output=True,
			text=True,
			timeout=25,
		)
		if proc.returncode == 0 and dest_path.exists() and dest_path.stat().st_size > 0:
			return True, "Microsoft Office COM dönüştürücüsü"
		return False, (proc.stderr or proc.stdout or "Office otomasyonu başarısız").strip()[:180]
	except Exception as exc:
		return False, str(exc)[:180]


def _try_libreoffice_convert(src_path: Path, out_dir: Path, target_ext_no_dot: str) -> Path | None:
	soffice = shutil.which("soffice") or shutil.which("libreoffice")
	if not soffice:
		return None
	try:
		proc = subprocess.run(
			[soffice, "--headless", "--convert-to", target_ext_no_dot, "--outdir", str(out_dir), str(src_path)],
			capture_output=True,
			timeout=25,
		)
		cand = out_dir / f"{src_path.stem}.{target_ext_no_dot}"
		if proc.returncode == 0 and cand.exists() and cand.stat().st_size > 0:
			return cand
	except Exception:
		pass
	return None


def convert_legacy_office_to_modern(
	src_path: Path,
	evrak_dir: Path,
	unique_path_fn: Callable[[Path, str, str], Path],
	*,
	allow_com_automation: bool = True,
) -> tuple[bool, Path | None, str]:
	"""
	Eski Office dosyalarını (`.xls`, `.doc`, `.ppt`) modern OOXML karşılıklarına (`.xlsx`, `.docx`, `.pptx`) dönüştürür:
	1) Zaten ZIP/OOXML kapsayıcısıysa doğrudan modern uzantıyla kopyalar.
	2) e-Okul / MEBBİS HTML-tablo / TSV `.xls` veya RTF / HTML / Metin `.doc` ise saf Python ile anında dönüştürür.
	3) İkili OLE2 (`D0 CF 11 E0`) dosyasıysa LibreOffice veya Windows yerel Microsoft Office COM otomasyonunu dener.
	"""
	if not src_path.exists():
		return False, None, "Kaynak dosya bulunamadı."

	ext = src_path.suffix.lower()
	target_ext_map = {".xls": ".xlsx", ".doc": ".docx", ".ppt": ".pptx"}
	if ext not in target_ext_map:
		return False, None, f"`{ext}` eski Office formatı değil."

	target_ext = target_ext_map[ext]
	dest_path = unique_path_fn(evrak_dir, src_path.stem, target_ext)
	raw_bytes = src_path.read_bytes()
	if not raw_bytes:
		return False, None, "Dosya boş."

	# 1. Zaten ZIP tabanlı OOXML ise doğrudan kopyala
	if raw_bytes[:4] == b"PK\x03\x04":
		dest_path.write_bytes(raw_bytes)
		return True, dest_path, f"✅ `{src_path.name}` zaten modern OOXML yapısında olduğu için `{dest_path.name}` olarak hazırlandı."

	is_ole2_binary = raw_bytes[:8].startswith(b"\xd0\xcf\x11\xe0")

	# 2. Metin / HTML / TSV / RTF tabanlı e-Okul & MEBBİS çıktıları (%100 Saf Python)
	if not is_ole2_binary:
		decoded = ""
		for enc in ("utf-8-sig", "utf-16", "cp1254", "iso-8859-9", "latin-1"):
			try:
				decoded = raw_bytes.decode(enc)
				break
			except Exception:
				continue

		if ext == ".xls" and decoded.strip():
			rows = _parse_html_or_tsv_rows(decoded)
			if rows:
				import openpyxl
				from openpyxl.styles import Font

				wb = openpyxl.Workbook()
				ws = wb.active
				ws.title = "Aktarilan_Tablo"
				for ri, r_vals in enumerate(rows, start=1):
					for ci, val in enumerate(r_vals, start=1):
						c = ws.cell(row=ri, column=ci, value=_parse_typed_excel_input(val))
						if ri == 1:
							c.font = Font(bold=True)
				wb.save(dest_path)
				return True, dest_path, f"✅ `{src_path.name}` tablosu `{dest_path.name}` formatına başarıyla dönüştürüldü."

		if ext == ".doc" and decoded.strip():
			if decoded.lstrip().startswith("{\\rtf"):
				clean_txt = _strip_basic_rtf(decoded)
				html_body = "".join(f"<p>{html.escape(ln)}</p>" for ln in clean_txt.splitlines()) or "<p></p>"
				save_rich_html_to_docx(None, dest_path, {"html": html_body})
				return True, dest_path, f"✅ RTF tabanlı `{src_path.name}` belgesi `{dest_path.name}` formatına dönüştürüldü."
			if "<html" in decoded.lower() or "<p" in decoded.lower() or "<table" in decoded.lower():
				save_rich_html_to_docx(None, dest_path, {"html": decoded})
				return True, dest_path, f"✅ HTML tabanlı `{src_path.name}` belgesi `{dest_path.name}` formatına dönüştürüldü."
			html_body = "".join(f"<p>{html.escape(ln)}</p>" for ln in decoded.splitlines() if ln.strip()) or "<p></p>"
			save_rich_html_to_docx(None, dest_path, {"html": html_body})
			return True, dest_path, f"✅ Metin tabanlı `{src_path.name}` belgesi `{dest_path.name}` formatına dönüştürüldü."

	# 3. İkili OLE2 (.doc / .xls / .ppt) -> LibreOffice veya Windows yerel Office COM otomasyonu
	import tempfile as _tempfile
	with _tempfile.TemporaryDirectory() as tmp_d:
		lo_out = _try_libreoffice_convert(src_path, Path(tmp_d), target_ext.lstrip("."))
		if lo_out is not None and lo_out.exists():
			dest_path.write_bytes(lo_out.read_bytes())
			return True, dest_path, f"✅ `{src_path.name}` LibreOffice aracılığıyla `{dest_path.name}` formatına dönüştürüldü."

	if allow_com_automation and sys.platform == "win32":
		ok_com, info_com = _try_windows_com_office_convert(src_path, dest_path, ext)
		if ok_com and dest_path.exists():
			return True, dest_path, f"✅ `{src_path.name}` yerel Microsoft Office aracılığıyla `{dest_path.name}` formatına dönüştürüldü."

	return (
		False,
		None,
		f"`{src_path.name}` ikili (OLE2) eski Office biçimindedir ve bu bilgisayarda otomatik dönüştürücü (Microsoft Office / LibreOffice) bulunamadı. "
		f"Üstteki **{get_office_app_button_label(ext)}** düğmesiyle sistem görüntüleyicisinde açabilirsiniz.",
	)


def try_extract_legacy_xls_preview_rows(file_path: Path, max_rows: int = 40) -> tuple[list[str], list[list[str]]]:
	"""`.xls` dosyası metin/HTML/TSV tabanlıysa kapak ve önizleme için başlık ve satırları güvenle okur."""
	try:
		raw = file_path.read_bytes()
		if raw[:8].startswith(b"\xd0\xcf\x11\xe0"):
			return [], []
		for enc in ("utf-8-sig", "utf-16", "cp1254", "iso-8859-9", "latin-1"):
			try:
				txt = raw.decode(enc)
				rows = _parse_html_or_tsv_rows(txt)
				if rows:
					max_c = min(10, max(len(r) for r in rows[:max_rows]))
					norm = [r[:max_c] + [""] * max(0, max_c - len(r)) for r in rows[:max_rows]]
					return norm[0], norm[1:]
			except Exception:
				continue
	except Exception:
		pass
	return [], []


def emit_office_widget(ui_mod: Any, markup_html: str, script_html: str = "") -> None:
	"""
	`revir_ui.markdown` fonksiyonunun `<style>` etiketi içeren dizgileri `styles_parts` içine alıp
	gövde DOM'una basmama davranışına tam uyum sağlamak için `<style>...</style>` bloklarını ve
	gövde HTML'ini iki ayrı çağrıyla güvenli şekilde yayınlar.
	"""
	raw = str(markup_html or "")
	styles = _re.findall(r"<style\b[^>]*>.*?</style>", raw, flags=_re.IGNORECASE | _re.DOTALL)
	dom_only = _re.sub(r"<style\b[^>]*>.*?</style>", "", raw, flags=_re.IGNORECASE | _re.DOTALL).strip()
	if styles:
		ui_mod.markdown("\n".join(styles), unsafe_allow_html=True)
	if dom_only:
		ui_mod.markdown(dom_only, unsafe_allow_html=True)
	if script_html:
		ui_mod.components.v1.html(script_html, height=0)
