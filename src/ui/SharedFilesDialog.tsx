import {Modal} from './Menu';

export function SharedFilesDialog({files,onOpen,onDiscard,onClose}:{
  files:File[];onOpen:(file:File)=>void;onDiscard:()=>void;onClose:()=>void;
}) {
  return <Modal title="Archivos compartidos" onClose={onClose} footer={<>
    <button onClick={onClose}>Más tarde</button>
    <button onClick={onDiscard}>Descartar envío</button>
  </>}>
    <p>Elegí qué archivo abrir. Los archivos recibidos solo están en este dispositivo y no se suben a ningún servidor.</p>
    <ul className="recent-list">{files.map((file,i)=><li key={`${i}-${file.name}`}>
      <button className="recent-open" onClick={()=>onOpen(file)}>
        <b>{file.name}</b><span>{(file.size/1024).toFixed(1)} KB · Abrir</span>
      </button>
    </li>)}</ul>
    <p className="hint">Los restantes quedan disponibles en Archivo → Archivos compartidos durante esta sesión.
      Si hay cambios sin guardar, se pedirá confirmación antes de reemplazarlos.</p>
  </Modal>;
}
