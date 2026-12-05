// Avisos breves en la esquina de la pantalla
import { $ } from './dom.js';

// tone: 'success' | 'warn' | 'error' | 'info'. Usa los mismos avisos .notice de la página.
export function showToast(message, tone = 'info') {
    const body = $('toastMessage');
    body.textContent = message;
    body.className = `toast-body notice notice-${tone}`;
    bootstrap.Toast.getOrCreateInstance($('liveToast')).show();
}

export function hideToast() {
    bootstrap.Toast.getInstance($('liveToast'))?.hide();
}
