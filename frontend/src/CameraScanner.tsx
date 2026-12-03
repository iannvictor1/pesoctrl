import { useEffect, useRef, useState } from 'react';
import { BrowserMultiFormatReader } from '@zxing/browser';
import type { IScannerControls } from '@zxing/browser';
import { BarcodeFormat, DecodeHintType } from '@zxing/library';
import { Camera, Flashlight, X } from 'lucide-react';
import { cameraDisponivel, enderecoHttps } from './camera';

type Props = {
  titulo: string;
  continuo?: boolean;
  feedback?: string;
  onLeitura: (texto: string) => void;
  onFechar: () => void;
  // Pergunta pendente exibida sobre a câmera (ex.: etiqueta repetida no inventário).
  confirmacao?: { mensagem: string; onConfirmar: () => void; onDescartar: () => void };
};

// Mesmo código visto de novo dentro deste intervalo é a mesma etiqueta ainda na frente da câmera.
const INTERVALO_MESMA_LEITURA_MS = 2500;
const FORMATOS = [BarcodeFormat.QR_CODE, BarcodeFormat.DATA_MATRIX, BarcodeFormat.CODE_128, BarcodeFormat.EAN_13, BarcodeFormat.EAN_8, BarcodeFormat.ITF, BarcodeFormat.CODE_39, BarcodeFormat.UPC_A];

export default function CameraScanner({ titulo, continuo = false, feedback, confirmacao, onLeitura, onFechar }: Props) {
  const video = useRef<HTMLVideoElement>(null);
  const controles = useRef<IScannerControls | null>(null);
  const ultima = useRef({ texto: '', em: 0 });
  const callbacks = useRef({ onLeitura, onFechar });
  callbacks.current = { onLeitura, onFechar };
  const [erro, setErro] = useState('');
  const [lanterna, setLanterna] = useState<boolean | null>(null);
  const [lidas, setLidas] = useState(0);

  useEffect(() => {
    if (!cameraDisponivel()) {
      setErro('A câmera só funciona com o sistema aberto em HTTPS.');
      return;
    }
    let ativo = true;
    const hints = new Map<DecodeHintType, unknown>([[DecodeHintType.POSSIBLE_FORMATS, FORMATOS], [DecodeHintType.TRY_HARDER, true]]);
    const leitor = new BrowserMultiFormatReader(hints, { delayBetweenScanAttempts: 120, delayBetweenScanSuccess: 300 });
    leitor.decodeFromConstraints({ audio: false, video: { facingMode: { ideal: 'environment' } } }, video.current!, result => {
      if (!result || !ativo) return;
      const texto = result.getText();
      const agora = Date.now();
      const repetida = texto === ultima.current.texto && agora - ultima.current.em < INTERVALO_MESMA_LEITURA_MS;
      ultima.current = { texto, em: agora };
      if (repetida) return;
      navigator.vibrate?.(80);
      setLidas(n => n + 1);
      callbacks.current.onLeitura(texto);
      if (!continuo) {
        ativo = false;
        controles.current?.stop();
        callbacks.current.onFechar();
      }
    }).then(c => {
      if (!ativo) { c.stop(); return; }
      controles.current = c;
      if (c.switchTorch) setLanterna(false);
    }).catch(e => {
      const nome = e instanceof DOMException ? e.name : '';
      setErro(nome === 'NotAllowedError' ? 'Permissão da câmera negada. Libere a câmera nas configurações do navegador para este site.'
        : nome === 'NotFoundError' ? 'Nenhuma câmera encontrada neste aparelho.'
        : `Não foi possível abrir a câmera: ${e instanceof Error ? e.message : e}`);
    });
    return () => { ativo = false; controles.current?.stop(); controles.current = null; };
  }, [continuo]);

  async function alternarLanterna() {
    if (lanterna === null || !controles.current?.switchTorch) return;
    try { await controles.current.switchTorch(!lanterna); setLanterna(!lanterna); } catch { setLanterna(null); }
  }

  return <div className="inv-camera" role="dialog" aria-modal="true" aria-label={titulo}>
    <header><Camera size={20} /><strong>{titulo}</strong><button type="button" aria-label="Fechar câmera" onClick={onFechar}><X size={22} /></button></header>
    {erro ? <div className="inv-camera-error">
      <p>{erro}</p>
      {!window.isSecureContext && <a href={enderecoHttps()}>Abrir em HTTPS</a>}
    </div> : <div className="inv-camera-view"><video ref={video} muted playsInline /><span className="inv-camera-frame" /></div>}
    <footer>
      {confirmacao && <div className="inv-camera-confirm" role="alertdialog" aria-label="Etiqueta repetida">
        <strong>Etiqueta repetida</strong>
        <p>{confirmacao.mensagem}</p>
        <div><button type="button" className="inv-camera-done" onClick={confirmacao.onConfirmar}>É outra caixa</button><button type="button" onClick={confirmacao.onDescartar}>Mesma caixa</button></div>
      </div>}
      <p>{feedback || (continuo ? 'Aponte para cada etiqueta. Cada leitura é gravada automaticamente.' : 'Aponte para o código.')}</p>
      <div>
        {continuo && <span>{lidas} leitura(s) nesta abertura</span>}
        {lanterna !== null && <button type="button" onClick={alternarLanterna}><Flashlight size={18} />{lanterna ? 'Desligar luz' : 'Ligar luz'}</button>}
        <button type="button" className="inv-camera-done" onClick={onFechar}>{continuo ? 'Concluir' : 'Cancelar'}</button>
      </div>
    </footer>
  </div>;
}
