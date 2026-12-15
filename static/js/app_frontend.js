// ── Sidebar responsive ──────────────────────────────────────
function setSidebarOpen(isOpen) {
  const sidebar = document.getElementById('sidebar');
  const overlay = document.getElementById('sidebarOverlay');
  if (!sidebar) return;
  sidebar.classList.toggle('open', isOpen);
  if (overlay) overlay.classList.toggle('open', isOpen);
  const menuBtn = document.getElementById('menuBtn');
  if (menuBtn) {
    menuBtn.setAttribute('aria-expanded', String(isOpen));
    menuBtn.setAttribute('aria-label', isOpen ? 'Cerrar menú de navegación' : 'Abrir menú de navegación');
  }
  document.body.style.overflow = isOpen ? 'hidden' : '';
}

function toggleSidebar() {
  const sidebar = document.getElementById('sidebar');
  if (sidebar) setSidebarOpen(!sidebar.classList.contains('open'));
}

document.addEventListener('keydown', function(event) {
  if (event.key === 'Escape') {
    const sidebar = document.getElementById('sidebar');
    if (sidebar && sidebar.classList.contains('open')) {
      setSidebarOpen(false);
      const menuBtn = document.getElementById('menuBtn');
      if (menuBtn) menuBtn.focus();
    }
  }
});

// Cerrar sidebar al cambiar a pantalla grande
window.addEventListener('resize', function() {
  if (window.innerWidth > 768) {
    setSidebarOpen(false);
  }
});

// ── Estado de credenciales de Dropbox en sidebar ────────────
function setDropboxConfiguration(isConfigured, labelText) {
  const dot = document.getElementById('sidebarDropboxDot');
  const label = document.getElementById('sidebarDropboxLabel');
  if (dot) {
    dot.classList.remove('ok', 'off');
    if (isConfigured === true) {
      dot.classList.add('ok');
    } else if (isConfigured === false) {
      dot.classList.add('off');
    }
  }
  if (label && labelText) {
    label.textContent = labelText;
  }
}

document.addEventListener('DOMContentLoaded', function() {
  const dbxAttr = document.body.dataset.dropboxConfigured;
  if (dbxAttr === 'true') {
    setDropboxConfiguration(true, 'Dropbox configurado');
  } else if (dbxAttr === 'false') {
    setDropboxConfiguration(false, 'Dropbox sin credenciales');
  }

  const cookieNotice = document.getElementById('cookieNotice');
  if (cookieNotice) {
    const dismissCookieNotice = document.getElementById('dismissCookieNotice');
    let noticeDismissed = false;
    try {
      noticeDismissed = localStorage.getItem('sitravel-cookie-notice-dismissed') === 'true';
    } catch (error) {
      console.warn('No se pudo leer la preferencia del aviso de cookies.', error);
    }

    if (noticeDismissed) cookieNotice.hidden = true;
    document.body.classList.toggle('cookie-notice-visible', !cookieNotice.hidden);

    if (dismissCookieNotice) {
      dismissCookieNotice.addEventListener('click', function() {
        cookieNotice.hidden = true;
        document.body.classList.remove('cookie-notice-visible');
        try {
          localStorage.setItem('sitravel-cookie-notice-dismissed', 'true');
        } catch (error) {
          console.warn('No se pudo guardar la preferencia del aviso de cookies.', error);
        }
      });
    }

    document.querySelectorAll('[data-cookie-open]').forEach(function(button) {
      button.addEventListener('click', function() {
        cookieNotice.hidden = false;
        document.body.classList.add('cookie-notice-visible');
        const details = document.getElementById('cookieNoticeDetails');
        if (details) details.open = true;
      });
    });
  }

  // Interceptar envío de sincronización manual para mostrar estado sin JSON crudo
  const formSync = document.getElementById('formSync');
  if (formSync) {
    let syncPollTimer = null;

    async function consultarEstadoSync(jobId, btn, statusBox) {
      try {
        const resp = await fetch(`${formSync.dataset.statusUrl}/${jobId}`, {
          headers: { 'X-Requested-With': 'XMLHttpRequest' },
        });
        const data = await resp.json();

        if (statusBox) {
          statusBox.textContent = data.mensaje || 'Sincronizando con Dropbox...';
        }

        if (data.status === 'running') {
          syncPollTimer = setTimeout(
            () => consultarEstadoSync(jobId, btn, statusBox),
            1000,
          );
          return;
        }

        if (btn) btn.disabled = false;
        if (syncPollTimer) clearTimeout(syncPollTimer);

        if (resp.ok && data.status === 'ok') {
          setTimeout(() => window.location.reload(), 700);
        } else if (data.status === 'error') {
          setTimeout(() => window.location.reload(), 1200);
        }
      } catch (err) {
        if (btn) btn.disabled = false;
        if (statusBox) {
          statusBox.textContent = 'No se pudo consultar el progreso de la sincronización.';
        }
      }
    }

    formSync.addEventListener('submit', async function(e) {
      e.preventDefault();
      const btn = formSync.querySelector('button[type="submit"]');
      const statusBox = document.getElementById('syncStatusMsg');
      if (btn) btn.disabled = true;
      if (statusBox) {
        statusBox.textContent = 'Sincronizando con Dropbox...';
        statusBox.style.display = 'block';
      }

      try {
        const resp = await fetch(formSync.action, {
          method: 'POST',
          headers: {
            'X-Requested-With': 'XMLHttpRequest',
            'X-CSRFToken': formSync.querySelector('input[name="csrf_token"]').value,
          },
        });
        const data = await resp.json();
        if (statusBox) {
          statusBox.textContent = data.mensaje || (resp.ok ? 'Sincronización completada.' : 'Error al sincronizar.');
        }
        if (resp.status === 202 && data.status === 'running' && data.job_id) {
          consultarEstadoSync(data.job_id, btn, statusBox);
        } else if (resp.status === 409) {
          if (data.job_id) {
            consultarEstadoSync(data.job_id, btn, statusBox);
          } else if (btn) {
            btn.disabled = false;
          }
        } else {
          if (btn) btn.disabled = false;
        }
      } catch (err) {
        if (statusBox) {
          statusBox.textContent = 'Error de red al sincronizar con Dropbox.';
        }
        if (btn) btn.disabled = false;
      }
    });
  }
});
// Descargas pesadas (Excel completo): evita clics repetidos mientras se genera el archivo.
document.addEventListener('click', function(event) {
  const enlace = event.target.closest('[data-descarga-larga]');
  if (!enlace) return;
  if (enlace.dataset.ocupado === '1') {
    event.preventDefault();
    return;
  }
  enlace.dataset.ocupado = '1';
  enlace.setAttribute('aria-busy', 'true');
  enlace.classList.add('is-busy');
  const textoOriginal = enlace.lastChild && enlace.lastChild.nodeType === Node.TEXT_NODE
    ? enlace.lastChild.textContent : null;
  if (textoOriginal !== null) enlace.lastChild.textContent = ' Generando Excel…';
  setTimeout(function() {
    enlace.dataset.ocupado = '';
    enlace.removeAttribute('aria-busy');
    enlace.classList.remove('is-busy');
    if (textoOriginal !== null) enlace.lastChild.textContent = textoOriginal;
  }, 30000);
});
