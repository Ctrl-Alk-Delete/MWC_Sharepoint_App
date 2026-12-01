import * as React from 'react';

export default function Modal({ open, title, onClose, children, side = false, className = '', closeLabel, onEscape, lockPage = false, closeDisabled = false }: {
  open: boolean; title: string; onClose: () => void; children: React.ReactNode; side?: boolean;
  className?: string; closeLabel?: string; onEscape?: () => void; lockPage?: boolean; closeDisabled?: boolean;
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
    const overflow = document.body.style.overflow;
    const scroll = { x: window.scrollX, y: window.scrollY };
    if (lockPage) document.body.style.overflow = 'hidden';
    dialog.showModal(); heading.current?.focus();
    return () => {
      dialog.close();
      if (lockPage) document.body.style.overflow = overflow;
      if (opener?.isConnected) opener.focus({ preventScroll: true });
      if (lockPage) window.scrollTo(scroll.x, scroll.y);
    };
  }, [open, lockPage]);
  return <dialog ref={ref} className={`modal ${side ? 'sidePanel' : 'previewDialog'} ${className}`} aria-labelledby={titleId} onCancel={event => { event.preventDefault(); event.stopPropagation(); if (onEscape) onEscape(); else close.current(); }}>
    <div className="modalHeading"><h2 ref={heading} id={titleId} tabIndex={-1}>{title}</h2><button type="button" disabled={closeDisabled} aria-label={closeLabel || `Close ${title}`} onClick={() => close.current()}>{closeLabel || 'Close ×'}</button></div>
    {open && children}
  </dialog>;
}
