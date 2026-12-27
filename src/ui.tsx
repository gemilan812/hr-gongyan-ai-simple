import { useEffect, useLayoutEffect, useRef, type ReactNode, type TextareaHTMLAttributes } from 'react'
import { Check, CloudOff, X } from 'lucide-react'
import { revisedParts } from './revision.mjs'

export type Notice = { message: string; error?: boolean }

export function StatusNotice({ notice, close }: { notice: Notice; close: () => void }) {
  return <div className={'notice ' + (notice.error ? 'error' : 'success')} role={notice.error ? 'alert' : 'status'}>
    {notice.error ? <CloudOff size={17}/> : <Check size={17}/>}<span>{notice.message}</span>
    <button className="icon-button" type="button" aria-label="关闭消息" onClick={close}><X size={17}/></button>
  </div>
}

export function Dialog({ children, title, close, wide = false }: {
  children: ReactNode; title: string; close: () => void; wide?: boolean
}) {
  const ref = useRef<HTMLDialogElement>(null)
  useEffect(() => { ref.current?.showModal() }, [])
  return <dialog ref={ref} className={'dialog' + (wide ? ' wide-dialog' : '')} aria-label={title} onCancel={e => { e.preventDefault(); close() }}>
    <div className="panel-heading"><h2>{title}</h2><button className="icon-button" onClick={close} aria-label="关闭"><X size={19}/></button></div>
    {children}
  </dialog>
}

export function Highlight({ before, value }: { before: string | undefined; value: string }) {
  return <>{revisedParts(before, value).map((part, index) => part.changed ? <mark key={index}>{part.value}</mark> : <span key={index}>{part.value}</span>)}</>
}


function fitContent(node: HTMLTextAreaElement) {
  if (!node.clientWidth) return
  const border = node.offsetHeight - node.clientHeight
  node.style.height = 'auto'
  node.style.height = (node.scrollHeight + border + 1) + 'px'
}

export function AutoTextarea(props: TextareaHTMLAttributes<HTMLTextAreaElement>) {
  const ref = useRef<HTMLTextAreaElement>(null)
  useLayoutEffect(() => {
    if (ref.current) fitContent(ref.current)
  }, [props.value, props.rows, props.placeholder])
  useLayoutEffect(() => {
    const node = ref.current!
    let width = node.clientWidth
    const observer = new ResizeObserver(() => {
      if (width !== node.clientWidth) {
        width = node.clientWidth
        fitContent(node)
      }
    })
    observer.observe(node)
    const onFont = () => fitContent(node)
    document.fonts.addEventListener('loadingdone', onFont)
    return () => {
      observer.disconnect()
      document.fonts.removeEventListener('loadingdone', onFont)
    }
  }, [])
  return <textarea {...props} ref={ref}/>
}
