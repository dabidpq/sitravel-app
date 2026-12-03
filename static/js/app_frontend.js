// ── Sidebar responsive ──────────────────────────────────────
function toggleSidebar() {
  const sidebar = document.getElementById('sidebar');
  const overlay = document.getElementById('sidebarOverlay');
  if (!sidebar) return;
  sidebar.classList.toggle('open');
  if (overlay) overlay.classList.toggle('open');
  document.body.style.overflow = sidebar.classList.contains('open') ? 'hidden' : '';
}

// Cerrar sidebar al cambiar a pantalla grande
window.addEventListener('resize', function() {
  if (window.innerWidth > 768) {
    const sidebar = document.getElementById('sidebar');
    const overlay = document.getElementById('sidebarOverlay');
    if (sidebar) sidebar.classList.remove('open');
    if (overlay) overlay.classList.remove('open');
    document.body.style.overflow = '';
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