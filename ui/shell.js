// Page shell shared by the editor and the Queries panel: theme, toasts, "⋯" menu.
//   PQ.shell.toast(text, kind, actionLabel, onAction)   kind: 'ok' | 'error' | 'warn' | '' ; returns { close() }
//   PQ.shell.applyTheme()   set html[data-theme] from the remembered choice (light | dark | auto = follow the OS)
//   PQ.shell.cycleTheme()   auto -> light -> dark -> auto, remembered in localStorage "pq_theme"
//   PQ.shell.moreMenu(buttonEl, menuEl)   the button opens / closes the menu; a click elsewhere or Esc closes it
(function (root) {
    'use strict'
    const PQ = root.PQ = root.PQ || {}
    const KEY = 'pq_theme'

    // ---------- theme ----------

    function themeChoice() {
        let t = ''
        try { t = root.localStorage.getItem(KEY) || '' } catch (e) { t = '' }
        return t === 'light' || t === 'dark' ? t : 'auto'
    }

    function osDark() {
        try { return !!(root.matchMedia && root.matchMedia('(prefers-color-scheme: dark)').matches) } catch (e) { return false }
    }

    function applyTheme() {
        const c = themeChoice()
        const t = c === 'auto' ? (osDark() ? 'dark' : 'light') : c
        document.documentElement.setAttribute('data-theme', t)
        return t
    }

    function cycleTheme() {
        const next = { auto: 'light', light: 'dark', dark: 'auto' }[themeChoice()]
        try { root.localStorage.setItem(KEY, next) } catch (e) { /* storage blocked: the theme still changes below */ }
        let shown = applyTheme()
        if (themeChoice() !== next) { // could not remember it: change it for this window only
            shown = next === 'auto' ? (osDark() ? 'dark' : 'light') : next
            document.documentElement.setAttribute('data-theme', shown)
        }
        toast('Theme: ' + (next === 'auto' ? 'same as Windows (' + shown + ')' : next), '')
        return next
    }

    // ---------- toasts ----------

    let lastText = '', lastAt = 0

    function toast(text, kind, actionLabel, onAction, ms) {
        const none = { close: function () { } }
        if (!text || !document.body) return none
        const now = Date.now()
        // the same message again while it is still fresh: one toast is enough
        if (!actionLabel && text === lastText && now - lastAt < 6000) return none
        lastText = text; lastAt = now
        let box = document.getElementById('pqToasts')
        if (!box) {
            box = document.createElement('div')
            box.id = 'pqToasts'
            box.className = 'toasts'
            box.setAttribute('aria-live', 'polite')
            document.body.appendChild(box)
        }
        const t = document.createElement('div')
        t.className = 'toast' + (kind ? ' ' + kind : '')
        t.setAttribute('role', kind === 'error' ? 'alert' : 'status')
        const span = document.createElement('span')
        span.className = 't'
        span.textContent = text
        t.appendChild(span)
        let timer = null
        const close = () => {
            clearTimeout(timer)
            if (t.parentNode) t.parentNode.removeChild(t)
        }
        if (actionLabel) {
            const b = document.createElement('button')
            b.textContent = actionLabel
            b.onclick = () => {
                close()
                if (onAction) onAction()
            }
            t.appendChild(b)
        }
        while (box.children.length >= 3) box.removeChild(box.firstChild)
        box.appendChild(t)
        timer = setTimeout(close, ms || (actionLabel ? 8000 : 4000))
        return { close: close }
    }

    // ---------- "⋯" menu ----------

    function moreMenu(btn, menu) {
        if (!btn || !menu) return
        const close = () => { menu.classList.add('hidden'); btn.setAttribute('aria-expanded', 'false') }
        btn.setAttribute('aria-haspopup', 'true')
        close()
        btn.addEventListener('click', ev => {
            ev.stopPropagation()
            const open = menu.classList.contains('hidden')
            menu.classList.toggle('hidden', !open)
            btn.setAttribute('aria-expanded', open ? 'true' : 'false')
        })
        menu.addEventListener('click', ev => {
            let e = ev.target
            while (e && e !== menu && e.tagName !== 'BUTTON') e = e.parentNode
            if (e && e !== menu) close()
        })
        document.addEventListener('click', ev => { if (!menu.contains(ev.target)) close() })
        document.addEventListener('keydown', ev => { if (ev.key === 'Escape') close() })
    }

    // ---------- keys and events ----------

    // T = next theme (not while typing, not with Ctrl / Alt / Shift)
    document.addEventListener('keydown', ev => {
        if (ev.ctrlKey || ev.altKey || ev.metaKey || ev.shiftKey) return
        if (ev.key !== 't' && ev.key !== 'T') return
        const el = ev.target || {}
        const tag = String(el.tagName || '').toLowerCase()
        if (tag === 'input' || tag === 'textarea' || tag === 'select' || el.isContentEditable) return
        ev.preventDefault()
        cycleTheme()
    })
    // another page of the add-in changed the theme
    root.addEventListener('storage', ev => { if (ev.key === KEY) applyTheme() })
    // "auto" follows the OS when it changes
    try {
        const mq = root.matchMedia('(prefers-color-scheme: dark)')
        const onOs = () => { if (themeChoice() === 'auto') applyTheme() }
        if (mq.addEventListener) mq.addEventListener('change', onOs)
        else if (mq.addListener) mq.addListener(onOs)
    } catch (e) { /* ignore */ }

    PQ.shell = { toast: toast, applyTheme: applyTheme, cycleTheme: cycleTheme, moreMenu: moreMenu, themeChoice: themeChoice }
    applyTheme()
})(window)
