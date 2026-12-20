/* Part of Red Ink (Ask Inky). Copyright (c) LawDigital AG, Switzerland.
 * File: confirm.js
 * Purpose: one yes/no question in the Red Ink design (2.1.13, BUG-11906).
 * License: Red Ink License; third-party attribution in embedded LICENSE.txt.
 */
(() => {
    'use strict';
    const ui = window.redInkUi;
    const yes = document.getElementById('confirm-yes');
    const no = document.getElementById('confirm-no');
    let answered = false;
    function answer(action) {
        if (answered) return;
        answered = true;
        yes.disabled = true;
        no.disabled = true;
        ui.post(action);
    }
    ui.on(message => {
        if (message.type !== 'confirm') return;
        ui.preferences(message);
        document.getElementById('confirm-question').textContent = String(message.question || '');
        if (message.yesKey) yes.textContent = ui.t(String(message.yesKey));
        yes.focus();
    });
    yes.addEventListener('click', () => answer('yes'));
    no.addEventListener('click', () => answer('no'));
    document.addEventListener('keydown', event => {
        if (event.key === 'Escape') answer('no');
    });
    ui.post('ready');
})();