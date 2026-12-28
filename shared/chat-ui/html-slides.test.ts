import { describe, expect, it } from 'vitest'
import { buildSrcdoc, cleanCss, cleanHtml, prepareHtmlSlide } from '../../PowerPointAiAddIn/web-src/htmlSlides'

describe('add_html_slide, page side', () => {
  it('drops scripts, handlers, remote sources and form controls from the markup', () => {
    const { body, slides } = cleanHtml(
      '<div class="slide" onclick="x()"><script>alert(1)</script><iframe src="http://a"></iframe><img src="http://x/i.png" onerror="y()"><img src="data:image/png;base64,AA=="><a href="javascript:z()">t</a><input><p onmouseover="1">hi</p></div>',
    )
    expect(slides).toBe(1)
    expect(body).not.toMatch(/script|iframe|onclick|onerror|onmouseover|javascript:|http:|<input/i)
    expect(body).toContain('data:image/png;base64,AA==')
    expect(body).toContain('hi')
  })

  it('removes @import and non-data url() from css, also inside style attributes', () => {
    expect(cleanCss('@import url(http://a/b.css); .a{background:url(http://x/y.png)} .b{background:url("data:image/png;base64,AA==")}')).toBe(
      ' .a{background:url(data:,)} .b{background:url("data:image/png;base64,AA==")}',
    )
    expect(cleanHtml('<div class="slide" style="background:url(http://x/y.png)"></div>').body).not.toContain('http://x')
  })

  it('puts the CSP first and gives the two scripts the same nonce; the model cannot end a script early', () => {
    const doc = buildSrcdoc('<div class="slide"></div>', '.a{}</style><script>evil()</script>', 'var x="</script>"', 'n0nce')
    expect(doc.indexOf('Content-Security-Policy')).toBeLessThan(doc.indexOf('<div class="slide">'))
    expect(doc).toContain("script-src 'nonce-n0nce'")
    expect(doc).toContain("connect-src data: blob:")
    expect(doc.match(/<script nonce="n0nce">/g)).toHaveLength(2)
    expect(doc.match(/<\/script>/g)).toHaveLength(2)
    expect(doc.match(/<\/style>/g)).toHaveLength(1)
    expect(doc.lastIndexOf('.slide{width:1920px;height:1080px')).toBeGreaterThan(doc.indexOf('.a{}'))
  })

  it('sends the host only the bytes and the position, never anything else the model sent', async () => {
    const r = await prepareHtmlSlide({ html: '<div class="slide">a</div>', css: '', position: 2, pptxBase64: 'EVIL' }, undefined, async () => new Uint8Array([80, 75, 3, 4]).buffer)
    expect(r).toEqual({ input: { pptxBase64: btoa('PK\x03\x04'), position: 2 } })
  })

  it('retries once, then reports the slide as skipped', async () => {
    let calls = 0
    const r = await prepareHtmlSlide({ html: '<div class="slide">a</div>' }, undefined, async () => {
      calls++
      throw new Error('boom')
    })
    expect(calls).toBe(2)
    expect(r).toMatchObject({ error: expect.stringContaining('boom') })
    let n = 0
    const ok = await prepareHtmlSlide({ html: '<div class="slide">a</div>' }, undefined, async () => {
      if (n++ === 0) throw new Error('first')
      return new ArrayBuffer(4)
    })
    expect(ok).toHaveProperty('input')
  })

  it('does not retry or send anything after Stop', async () => {
    const stop = new AbortController()
    let calls = 0
    const r = await prepareHtmlSlide({ html: '<div class="slide">a</div>' }, stop.signal, async () => {
      calls++
      stop.abort()
      throw new Error('stopped')
    })
    expect(calls).toBe(1)
    expect(r).toMatchObject({ error: expect.stringContaining('stopped by the user') })
  })

  it('refuses html with no .slide, empty html, and huge html without trying to convert', async () => {
    const never = async () => {
      throw new Error('must not run')
    }
    expect(await prepareHtmlSlide({ html: '<p>x</p>' }, undefined, never)).toMatchObject({ error: expect.stringContaining('class="slide"') })
    expect(await prepareHtmlSlide({}, undefined, never)).toMatchObject({ error: expect.stringContaining('missing') })
    expect(await prepareHtmlSlide({ html: '<div class="slide">' + 'x'.repeat(300001) + '</div>' }, undefined, never)).toMatchObject({ error: expect.stringContaining('over') })
  })
})
