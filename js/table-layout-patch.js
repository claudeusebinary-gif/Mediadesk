        (function () {
            var $ = function (i) { return document.getElementById(i) }, docs = $('docs'), KEY = 'docUi.v1';
            function load() { try { return JSON.parse(localStorage.getItem(KEY)) || {} } catch (e) { return {} } }
            function save(k, v) { try { var o = load(); o[k] = v; localStorage.setItem(KEY, JSON.stringify(o)) } catch (e) { } }
            var st = load();
            function isFocus() { return docs.classList.contains('focus') }
            function isTabs() { return docs.classList.contains('rb-tabs') }

            /* ---------- sidebar show / hide ---------- */
            var tog = $('docsidetog');
            function setSide(show, keep) {
                docs.classList.toggle('sidehide', !show); tog.setAttribute('aria-pressed', show ? 'true' : 'false');
                tog.title = (show ? 'Hide' : 'Show') + ' the sidebar (Ctrl+B)'; if (!keep) save('side', show);
                try { window.dispatchEvent(new Event('resize')) } catch (e) { }
            }
            tog.addEventListener('click', function () { setSide(docs.classList.contains('sidehide')) });
            document.addEventListener('keydown', function (e) {
                if (docs.hidden || !(e.ctrlKey || e.metaKey) || e.shiftKey || e.altKey || e.key.toLowerCase() !== 'b') return;
                if (getComputedStyle(tog).display === 'none') return;
                var t = e.target;
                /* Ctrl+B is Bold while typing in the page, so only take it when the caret is not in the document */
                if (t && (t.isContentEditable || /^(INPUT|TEXTAREA|SELECT)$/.test(t.tagName))) return;
                e.preventDefault(); tog.click();
            });
            if (st.side === false) setSide(false, true);

            /* ---------- ribbon display options ---------- */
            var menu = document.createElement('div'); menu.id = 'ribmenu'; menu.hidden = true; menu.setAttribute('role', 'menu');
            menu.innerHTML = '<div class="mh">Show Ribbon</div>' +
                '<button type="button" role="menuitemradio" data-m="full"><span class="ck"></span>Full-screen mode</button>' +
                '<button type="button" role="menuitemradio" data-m="tabs"><span class="ck"></span>Show tabs only</button>' +
                '<button type="button" role="menuitemradio" data-m="always"><span class="ck"></span>Always show Ribbon</button>';
            document.body.appendChild(menu);
            var openBtn = null;
            function mode() { return isFocus() ? 'full' : isTabs() ? 'tabs' : 'always' }
            function paint() {
                var m = mode();[].forEach.call(menu.querySelectorAll('button'), function (b) { var on = b.dataset.m === m; b.firstChild.textContent = on ? '✓' : ''; b.setAttribute('aria-checked', on ? 'true' : 'false') });
            }
            function closeMenu() { menu.hidden = true; if (openBtn) openBtn.setAttribute('aria-expanded', 'false'); openBtn = null }
            function openMenu(btn) {
                paint(); menu.hidden = false; openBtn = btn; btn.setAttribute('aria-expanded', 'true');
                var r = btn.getBoundingClientRect(), w = menu.offsetWidth, h = menu.offsetHeight;
                menu.style.left = Math.max(8, Math.min(innerWidth - w - 8, r.right - w)) + 'px';
                var top = r.bottom + 6; if (top + h > innerHeight - 8) top = Math.max(8, r.top - h - 6); menu.style.top = top + 'px';
                var f = menu.querySelector('[aria-checked="true"]'); if (f) f.focus();
            }
            function peekOff() { [].forEach.call(docs.querySelectorAll('#doctools.peek,#pdftools.peek'), function (t) { t.classList.remove('peek') }) }
            function setTabs(on, keep) { docs.classList.toggle('rb-tabs', on); peekOff(); if (!keep) save('ribbon', on ? 'tabs' : 'always'); try { window.dispatchEvent(new Event('resize')) } catch (e) { } }

            /* full-screen mode = the existing focus mode (hides sidebar and ribbon) + the browser's own full screen */
            function setFull(on) {
                var f = $('docfocus');
                if (on !== isFocus() && f) f.click();
                if (on) { try { var p = docs.requestFullscreen && docs.requestFullscreen(); if (p && p.catch) p.catch(function () { }) } catch (e) { } }
                else if (document.fullscreenElement) { try { document.exitFullscreen() } catch (e) { } }
            }
            document.addEventListener('fullscreenchange', function () { if (!document.fullscreenElement && isFocus()) setFull(false) });
            new MutationObserver(function () { if (!isFocus() && document.fullscreenElement === docs) { try { document.exitFullscreen() } catch (e) { } } }).observe(docs, { attributes: true, attributeFilter: ['class'] });

            menu.addEventListener('click', function (e) {
                var b = e.target.closest('button[data-m]'); if (!b) return; var m = b.dataset.m; closeMenu();
                if (m === 'full') { setFull(true) }
                else { if (isFocus()) setFull(false); setTabs(m === 'tabs') }
            });
            menu.addEventListener('keydown', function (e) {
                var bs = [].slice.call(menu.querySelectorAll('button')), i = bs.indexOf(document.activeElement);
                if (e.key === 'ArrowDown') { bs[(i + 1) % bs.length].focus(); e.preventDefault() }
                else if (e.key === 'ArrowUp') { bs[(i - 1 + bs.length) % bs.length].focus(); e.preventDefault() }
                else if (e.key === 'Escape') { var o = openBtn; closeMenu(); if (o) o.focus(); e.preventDefault(); e.stopPropagation() }
            });
            document.addEventListener('mousedown', function (e) {
                if (!menu.hidden && !menu.contains(e.target) && !(e.target.closest && e.target.closest('.rdo'))) closeMenu();
                if (isTabs() && !(e.target.closest && e.target.closest('#doctools,#pdftools,#ribmenu'))) peekOff();
            }, true);
            window.addEventListener('resize', function () { if (!menu.hidden) closeMenu() });

            /* add the arrow at the bottom-right of each ribbon (Documents and PDF) */
            function addArrow(tools) {
                if (!tools || tools.querySelector(':scope > .rdo')) return !!tools;
                if (!tools.querySelector(':scope > .rtabs')) return false;
                var row = document.createElement('div'); row.className = 'rdo';
                row.innerHTML = '<button type="button" aria-haspopup="menu" aria-expanded="false" title="Ribbon Display Options" aria-label="Ribbon Display Options"><svg viewBox="0 0 12 12"><path d="M2.5 4.5 6 8l3.5-3.5"/></svg></button>';
                row.firstChild.addEventListener('click', function (e) { e.stopPropagation(); if (!menu.hidden && openBtn === row.firstChild) closeMenu(); else openMenu(row.firstChild) });
                tools.appendChild(row);
                /* Show tabs only: clicking a tab opens its group of buttons under the tabs until you click away */
                tools.addEventListener('click', function (e) {
                    if (!isTabs()) return; var tb = e.target.closest('.rtabs button[data-p]');
                    if (tb) {
                        var was = tools.classList.contains('peek') && tb.classList.contains('on') && tb.dataset.wasOn === '1'; tools.classList.toggle('peek', !was);
                        [].forEach.call(tools.querySelectorAll('.rtabs button'), function (x) { x.dataset.wasOn = '' }); tb.dataset.wasOn = was ? '' : '1'; return
                    }
                    var cmd = e.target.closest('.rpane button'); if (cmd && !cmd.hasAttribute('aria-haspopup')) setTimeout(function () { tools.classList.remove('peek') }, 120);
                });
                return true;
            }
            document.addEventListener('keydown', function (e) { if (e.key === 'Escape' && isTabs() && docs.querySelector('.peek')) { peekOff() } }, true);
            var tries = 0, iv = setInterval(function () {
                var a = addArrow($('doctools')), b = addArrow($('pdftools')); tries++;
                if ((a && b) || tries > 40) { clearInterval(iv); if (st.ribbon === 'tabs') setTabs(true, true) }
            }, 150);
        })();
