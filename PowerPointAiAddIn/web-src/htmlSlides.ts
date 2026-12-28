// add_html_slide, page side. The model writes one slide as HTML; this turns it into a one-slide .pptx with dom-to-pptx
// inside <iframe sandbox="allow-scripts"> (no allow-same-origin, so the frame has no access to this page, its storage or the
// host bridge) and hands the bytes to the host, which inserts them. See htmlSlides.ts.md.

const FRAME_TIMEOUT_MS = 60000
const MAX_HTML = 300000
const MAX_CSS = 100000

// Whatever the model's markup holds, none of this is wanted in a slide. The frame's CSP is the real lock; this keeps the
// markup honest and the error messages useful.
const DROP = 'script,iframe,frame,frameset,object,embed,applet,link,meta,base,form,input,button,textarea,select,noscript,template,audio,video,source,track,canvas'

/** Model CSS without @import and without any url() that is not a data: URL (nothing is fetched in the frame anyway). */
export function cleanCss(css: string): string {
  return css.replace(/@import[^;]*;?/gi, '').replace(/url\(\s*(?!['"]?data:)[^)]*\)/gi, 'url(data:,)')
}

/** The model's markup as a safe body string, and how many `.slide` containers it holds. */
export function cleanHtml(html: string): { body: string; slides: number } {
  const doc = new DOMParser().parseFromString('<!doctype html><body>' + html, 'text/html')
  doc.querySelectorAll(DROP).forEach((e) => e.remove())
  doc.querySelectorAll('style').forEach((s) => (s.textContent = cleanCss(s.textContent ?? '')))
  doc.querySelectorAll('*').forEach((el) => {
    for (const attr of Array.from(el.attributes)) {
      const name = attr.name.toLowerCase()
      const value = attr.value.trim().toLowerCase()
      if (name.startsWith('on') || (['href', 'src', 'xlink:href', 'action', 'formaction', 'srcset'].includes(name) && !value.startsWith('data:image/') && !value.startsWith('#'))) el.removeAttribute(attr.name)
      else if (name === 'style') el.setAttribute('style', cleanCss(attr.value))
    }
  })
  return { body: doc.body.innerHTML, slides: doc.querySelectorAll('.slide').length }
}

/** The frame's whole document: CSP first (only the two nonce'd scripts run, nothing is fetched), then the slide, then the converter. */
export function buildSrcdoc(body: string, css: string, converter: string, nonce: string): string {
  const csp = `default-src 'none'; script-src 'nonce-${nonce}'; style-src 'unsafe-inline'; img-src data: blob:; font-src data:; connect-src data: blob:`
  const run = `(async()=>{try{
    const slides=[...document.querySelectorAll('.slide')];
    await Promise.all([...document.images].map((i)=>i.decode().catch(()=>{})));
    if(document.fonts&&document.fonts.ready)await document.fonts.ready;
    const blob=await domToPptx.exportToPptx(slides,{fileName:'slide.pptx',skipDownload:true});
    const buf=await blob.arrayBuffer();
    parent.postMessage({token:${JSON.stringify(nonce)},ok:true,buf},'*',[buf]);
  }catch(e){parent.postMessage({token:${JSON.stringify(nonce)},ok:false,error:String(e&&e.message||e)},'*')}})();`
  // </script inside the converter text or the model's CSS would end its element early.
  const safe = (s: string) => s.replace(/<\/(script|style)/gi, '<\\/$1')
  return (
    '<!doctype html><html><head><meta charset="utf-8">' +
    `<meta http-equiv="Content-Security-Policy" content="${csp}">` +
    // Our rules come last for the frame, so the model cannot resize the slide the converter reads.
    `<style>${safe(css)}\nhtml,body{margin:0;padding:0}.slide{width:1920px;height:1080px;position:relative;overflow:hidden;box-sizing:border-box}</style>` +
    `</head><body>${body}<script nonce="${nonce}">${safe(converter)}</script><script nonce="${nonce}">${run}</script></body></html>`
  )
}

let converterText: Promise<string> | undefined
function loadConverter(): Promise<string> {
  if (!converterText) {
    converterText = fetch(new URL('dom-to-pptx.js', document.baseURI).href).then((r) => {
      if (!r.ok) throw new Error('the slide converter file (web/dom-to-pptx.js) could not be loaded')
      return r.text()
    })
    converterText.catch(() => (converterText = undefined))
  }
  return converterText
}

function toBase64(buf: ArrayBuffer): string {
  const bytes = new Uint8Array(buf)
  let s = ''
  for (let i = 0; i < bytes.length; i += 32768) s += String.fromCharCode(...bytes.subarray(i, i + 32768))
  return btoa(s)
}

function runInFrame(srcdoc: string, nonce: string, signal?: AbortSignal): Promise<ArrayBuffer> {
  return new Promise((resolve, reject) => {
    const frame = document.createElement('iframe')
    frame.setAttribute('sandbox', 'allow-scripts')
    // Laid out at the real slide size (the converter measures the page) but out of sight.
    frame.style.cssText = 'position:fixed;left:-30000px;top:0;width:1920px;height:1080px;border:0;visibility:hidden'
    const done = (fn: () => void) => {
      clearTimeout(timer)
      window.removeEventListener('message', onMessage)
      signal?.removeEventListener('abort', onAbort)
      frame.remove()
      fn()
    }
    const onMessage = (e: MessageEvent) => {
      if (e.source !== frame.contentWindow || !e.data || e.data.token !== nonce) return
      if (e.data.ok) done(() => resolve(e.data.buf as ArrayBuffer))
      else done(() => reject(new Error(String(e.data.error))))
    }
    const onAbort = () => done(() => reject(new Error('stopped')))
    const timer = setTimeout(() => done(() => reject(new Error('the converter did not answer in time'))), FRAME_TIMEOUT_MS)
    window.addEventListener('message', onMessage)
    if (signal?.aborted) return onAbort()
    signal?.addEventListener('abort', onAbort)
    frame.srcdoc = srcdoc
    document.body.appendChild(frame)
  })
}

/** HTML slide(s) to .pptx bytes. Rejects with the reason. */
export async function htmlToPptx(html: string, css: string, signal?: AbortSignal): Promise<ArrayBuffer> {
  const { body, slides } = cleanHtml(html)
  if (slides === 0) throw new Error('the html has no element with class="slide"; wrap each slide in <div class="slide">')
  const converter = await loadConverter()
  const nonce = Array.from(crypto.getRandomValues(new Uint8Array(12)), (b) => b.toString(16).padStart(2, '0')).join('')
  return runInFrame(buildSrcdoc(body, cleanCss(css), converter, nonce), nonce, signal)
}

export type PreparedCall = { input: Record<string, unknown> } | { error: string }

/** Completes an add_html_slide call for the host: converts the model's html (one retry, as decided in #245) and replaces it with the bytes. */
export async function prepareHtmlSlide(input: Record<string, unknown>, signal?: AbortSignal, convert: typeof htmlToPptx = htmlToPptx): Promise<PreparedCall> {
  const html = typeof input.html === 'string' ? input.html : ''
  const css = typeof input.css === 'string' ? input.css : ''
  if (html.trim() === '') return { error: 'add_html_slide: html is missing.' }
  if (html.length > MAX_HTML || css.length > MAX_CSS) return { error: `add_html_slide: html is over ${MAX_HTML} characters or css over ${MAX_CSS}; make the slide simpler.` }
  if (cleanHtml(html).slides === 0) return { error: 'add_html_slide: the html has no element with class="slide"; wrap the slide in <div class="slide">.' }
  let last = ''
  for (let attempt = 0; attempt < 2; attempt++) {
    try {
      const buf = await convert(html, css, signal)
      // Only these two fields reach the host: whatever else the model sent (a pptxBase64 of its own) is dropped.
      return { input: { pptxBase64: toBase64(buf), ...(typeof input.position === 'number' ? { position: input.position } : {}) } }
    } catch (e) {
      last = e instanceof Error ? e.message : String(e)
      if (signal?.aborted) return { error: 'add_html_slide: stopped by the user, nothing was inserted.' }
    }
  }
  return { error: `add_html_slide: the slide could not be converted (${last}). It was skipped; carry on with the next slide and tell the user which one failed.` }
}
