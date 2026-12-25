/* Part of Red Ink (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
 * File: confirm.js
 * Purpose: one yes/no question in the Red Ink design (2.1.13, BUG-11906).
 * 2.1.16 (DARO UID 2237, BUG-13926): the window sizes itself to the question (message "fit"); server names and
 * e-mail addresses wrap only after a dot or @, never inside a part (e.g. not "vi-" / "inky01").
 * License: Red Ink License; third-party attribution in embedded LICENSE.txt.
 */
(() => {
    'use strict';
    const ui = window.redInkUi;
    const yes = document.getElementById('confirm-yes');
    const no = document.getElementById('confirm-no');
    const question = document.getElementById('confirm-question');
    let answered = false;
    let lastHeight = 0;
    function answer(action) {
        if (answered) return;
        answered = true;
        yes.disabled = true;
        no.disabled = true;
        ui.post(action);
    }
    // Text with host names / addresses as nodes: each part between dots stays whole, a break is allowed after . and @.
    function render(text) {
        question.textContent = '';
        const pattern = /[\w.+-]+@[\w-]+(?:\.[\w-]+)+|(?:[\w-]+\.)+[\w-]{2,}/g;
        let last = 0;
        for (const match of text.matchAll(pattern)) {
            if (match.index > last) question.append(text.slice(last, match.index));
            const host = document.createElement('span');
            host.className = 'confirm-host';
            for (const part of match[0].split(/(?<=[.@])/)) {
                // 2.1.17 (check-2116 S4-3): a very long part (e.g. a long mail local part) may break anywhere
                // instead of running out of the window.
                if (part.length > 40) {
                    host.append(part, document.createElement('wbr'));
                    continue;
                }
                const piece = document.createElement('span');
                piece.className = 'confirm-host-part';
                piece.textContent = part;
                host.append(piece, document.createElement('wbr'));
            }
            question.append(host);
            last = match.index + match[0].length;
        }
        if (last < text.length) question.append(text.slice(last));
    }
    // Height the page needs: content of the scroll area (with its padding) + the button row.
    function measure() {
        const scroll = document.querySelector('.settings-scroll');
        const inner = scroll && scroll.firstElementChild;
        const footer = document.querySelector('.settings-actions');
        if (!scroll || !inner || !footer) return;
        // From the first to the last child of the card (the card itself may stretch with the window, its children not).
        const first = inner.firstElementChild, lastChild = inner.lastElementChild;
        if (!first || !lastChild) return;
        const cs = getComputedStyle(scroll), is = getComputedStyle(inner);
        const fs = getComputedStyle(first), ls = getComputedStyle(lastChild);
        const content = lastChild.getBoundingClientRect().bottom + parseFloat(ls.marginBottom) -
            (first.getBoundingClientRect().top - parseFloat(fs.marginTop));
        const height = content + parseFloat(is.paddingTop) + parseFloat(is.paddingBottom) +
            parseFloat(is.borderTopWidth) + parseFloat(is.borderBottomWidth) +
            parseFloat(cs.paddingTop) + parseFloat(cs.paddingBottom) + footer.getBoundingClientRect().height;
        const rounded = Math.ceil(height);
        if (Math.abs(rounded - lastHeight) < 2) return;
        lastHeight = rounded;
        ui.post('fit', { height: rounded, dpr: window.devicePixelRatio || 1 });
    }
    ui.on(message => {
        if (message.type === 'measure') { lastHeight = 0; setTimeout(measure, 30); setTimeout(measure, 250); return; }
        if (message.type !== 'confirm') return;
        ui.preferences(message);
        render(String(message.question || ''));
        if (message.yesKey) yes.textContent = ui.t(String(message.yesKey));
        yes.focus();
        // setTimeout, not requestAnimationFrame: the window is invisible until the first fit, and a browser does not
        // run animation frames for an invisible window. Layout values are computed on demand all the same.
        setTimeout(measure, 0);
        setTimeout(measure, 200);
    });
    window.addEventListener('resize', () => { if (question.childNodes.length) setTimeout(measure, 0); });
    yes.addEventListener('click', () => answer('yes'));
    no.addEventListener('click', () => answer('no'));
    document.addEventListener('keydown', event => {
        if (event.key === 'Escape') answer('no');
    });
    ui.post('ready');
})();
