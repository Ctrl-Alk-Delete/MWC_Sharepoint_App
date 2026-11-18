import * as React from 'react';

export default function Modal({ open, title, onClose, children, side = false }: {
  open: boolean; title: string; onClose: () => void; children: React.ReactNode; side?: boolean;
}): React.ReactElement {
  const ref = React.useRef<HTMLDialogElement>(null);
  const heading = React.useRef<HTMLHeadingElement>(null);
  const titleId = React.useId();
  const close = React.useRef(onClose);
  close.current = onClose;
  React.useEffect(() => {
    if (!open || !ref.current) return;
    const dialog = ref.current;
    const opener = document.activeElement as HTMLElement;
    dialog.showModal(); heading.current?.focus();
    return () => { dialog.close(); if (opener?.isConnected) opener.focus(); };
  }, [open]);
  return <dialog ref={ref} className={side ? 'modal sidePanel' : 'modal previewDialog'} aria-labelledby={titleId} onCancel={event => { event.preventDefault(); close.current(); }}>
    <div className="modalHeading"><h2 ref={heading} id={titleId} tabIndex={-1}>{title}</h2><button type="button" aria-label={`Close ${title}`} onClick={() => close.current()}>Close ×</button></div>
    {open && children}
  </dialog>;
}
