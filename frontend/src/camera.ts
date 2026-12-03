// O navegador só libera a câmera em contexto seguro (HTTPS ou localhost).
export function cameraDisponivel() {
  return window.isSecureContext && !!navigator.mediaDevices?.getUserMedia;
}

export function enderecoHttps() {
  return `https://${window.location.hostname}:${import.meta.env.VITE_HTTPS_PORT || '5443'}${window.location.pathname}`;
}
