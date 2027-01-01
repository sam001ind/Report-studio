import { useEffect, useRef, useState } from 'react';
import { Camera } from 'lucide-react';

/** Takes photos of pages with the computer's camera. Each photo is passed to onCapture as a file. */
export default function ScanCamera({ onCapture, count, label, fileName }) {
  const video = useRef(null);
  const stream = useRef(null);
  const [state, setState] = useState('off');
  const [cameras, setCameras] = useState([]);
  const [message, setMessage] = useState('');

  const stop = () => {
    stream.current?.getTracks().forEach((t) => t.stop());
    stream.current = null;
  };
  useEffect(() => stop, []);

  const start = async (deviceId) => {
    stop();
    setState('starting');
    setMessage('');
    try {
      if (!navigator.mediaDevices?.getUserMedia) throw new Error('unsupported');
      stream.current = await navigator.mediaDevices.getUserMedia({
        video: { ...(deviceId ? { deviceId: { exact: deviceId } } : { facingMode: 'environment' }), width: { ideal: 2560 }, height: { ideal: 1920 } }
      });
      video.current.srcObject = stream.current;
      await video.current.play();
      setCameras((await navigator.mediaDevices.enumerateDevices()).filter((d) => d.kind === 'videoinput'));
      setState('on');
    } catch (err) {
      stop();
      setState('off');
      setMessage(
        err.name === 'NotAllowedError' ? 'The browser is blocking the camera. Allow it from the address bar, then try again.'
          : err.name === 'NotFoundError' ? 'No camera was found. Add photos with the box above instead.'
            : 'The camera could not be started. Another app may be using it.'
      );
    }
  };

  const capture = () => {
    const canvas = document.createElement('canvas');
    canvas.width = video.current.videoWidth;
    canvas.height = video.current.videoHeight;
    canvas.getContext('2d').drawImage(video.current, 0, 0);
    canvas.toBlob((blob) => onCapture(new File([blob], fileName || `scan_page_${count + 1}.jpg`, { type: 'image/jpeg' })), 'image/jpeg', 0.92);
  };

  return (
    <div className="card" style={{ margin: 0, padding: '14px' }}>
      <video ref={video} playsInline muted style={{ width: '100%', borderRadius: '8px', background: '#000', display: state === 'on' ? 'block' : 'none' }} />
      <div style={{ display: 'flex', gap: '8px', flexWrap: 'wrap', alignItems: 'center', marginTop: state === 'on' ? '10px' : 0 }}>
        {state === 'on' ? (
          <>
            <button type="button" onClick={capture}><Camera size={14} /> {label || `Take photo of page ${count + 1}`}</button>
            <button type="button" className="secondary" onClick={() => { stop(); setState('off'); }}>Turn camera off</button>
            {cameras.length > 1 && (
              <select aria-label="Camera" onChange={(e) => start(e.target.value)} style={{ width: 'auto' }}>
                {cameras.map((c, i) => <option key={c.deviceId} value={c.deviceId}>{c.label || `Camera ${i + 1}`}</option>)}
              </select>
            )}
          </>
        ) : (
          <button type="button" className="secondary" disabled={state === 'starting'} onClick={() => start()}><Camera size={14} /> {state === 'starting' ? 'Starting…' : 'Use the camera'}</button>
        )}
        {message && <span style={{ fontSize: '12.5px', color: 'var(--danger-ink)' }}>{message}</span>}
      </div>
    </div>
  );
}
