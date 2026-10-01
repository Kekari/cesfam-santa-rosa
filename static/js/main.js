// Script global para la plataforma CESFAM Santa Rosa

document.addEventListener('DOMContentLoaded', function() {
    // Manejo de Modales genéricos
    window.openModal = function(modalId) {
        const modal = document.getElementById(modalId);
        if (modal) {
            modal.classList.add('active');
        }
    };

    window.closeModal = function(modalId) {
        const modal = document.getElementById(modalId);
        if (modal) {
            modal.classList.remove('active');
        }
    };

    // Cerrar modal al hacer clic en el backdrop
    document.querySelectorAll('.modal-overlay').forEach(modal => {
        modal.addEventListener('click', function(e) {
            if (e.target === this) {
                this.classList.remove('active');
            }
        });
    });

    // Visor AJAX de log de procesamiento REM
    window.verLogREM = function(archivoId) {
        const modal = document.getElementById('modalLogREM');
        const contentElem = document.getElementById('modalLogContent');
        const titleElem = document.getElementById('modalLogTitle');

        if (!modal || !contentElem) return;

        contentElem.innerHTML = '<p class="text-muted"><i class="fas fa-spinner fa-spin"></i> Cargando registro de auditoría...</p>';
        modal.classList.add('active');

        fetch(`/rem/log-ajax/${archivoId}/`)
            .then(res => res.json())
            .then(data => {
                if (titleElem) {
                    titleElem.innerText = `Bitácora REM: ${data.nombre} (${data.mes} ${data.ano})`;
                }
                const formattedLog = data.log
                    .replace(/\n/g, '<br>')
                    .replace(/\[ALERTA\]/g, '<span class="badge badge-warning">ALERTA</span>')
                    .replace(/\[ERROR\]/g, '<span class="badge badge-danger">ERROR</span>')
                    .replace(/\[Creado\]/g, '<span class="badge badge-success">Creado</span>')
                    .replace(/\[Actualizado\]/g, '<span class="badge badge-info">Actualizado</span>');

                contentElem.innerHTML = `
                    <div style="background: #0f172a; color: #f8fafc; padding: 16px; border-radius: 8px; font-family: monospace; font-size: 12px; line-height: 1.6; max-height: 400px; overflow-y: auto;">
                        ${formattedLog}
                    </div>
                    <div style="margin-top: 14px; font-size: 12px; color: #64748b;">
                        <strong>Total indicadores procesados:</strong> ${data.calculados} | <strong>Estado:</strong> ${data.procesado ? 'Completado' : 'Fallido'}
                    </div>
                `;
            })
            .catch(err => {
                contentElem.innerHTML = `<div class="alert alert-danger">Error al cargar la información: ${err}</div>`;
            });
    };
});
