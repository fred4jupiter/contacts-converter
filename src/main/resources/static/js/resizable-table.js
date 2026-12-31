"use strict";

/*
 * Makes the columns of tables with the class "resizable-table" resizable: drag the right border of a column header or
 * focus it and use the arrow keys. A double click resets all columns. The widths are kept in the browser, using the id of
 * the table.
 */
$(function () {
    const MIN_WIDTH = 50;
    const KEY_STEP = 10;

    $('.resizable-table').each(function () {
        const table = this;
        const headers = Array.from(table.tHead.rows[0].cells);
        const storageKey = 'columnWidths.' + table.id;

        function applyWidths(widths) {
            headers.forEach((header, i) => header.style.width = widths[i] + 'px');
            table.style.width = widths.reduce((sum, width) => sum + width, 0) + 'px';
            table.classList.add('resized');
        }

        function currentWidths() {
            return headers.map(header => header.getBoundingClientRect().width);
        }

        function resize(widths, index, width) {
            applyWidths(widths.with(index, Math.max(MIN_WIDTH, width)));
        }

        function reset() {
            headers.forEach(header => header.style.width = '');
            table.style.width = '';
            table.classList.remove('resized');
            store(null);
        }

        // the storage may be disabled in the browser, the widths are not kept then
        function store(widths) {
            try {
                if (widths) {
                    localStorage.setItem(storageKey, JSON.stringify(widths));
                } else {
                    localStorage.removeItem(storageKey);
                }
            } catch (e) {
                console.warn('Could not store column widths', e);
            }
        }

        function load() {
            try {
                const widths = JSON.parse(localStorage.getItem(storageKey));
                const valid = Array.isArray(widths) && widths.length === headers.length && widths.every(width => width >= MIN_WIDTH);
                return valid ? widths : null;
            } catch (e) {
                return null;
            }
        }

        headers.forEach((header, index) => {
            const handle = document.createElement('span');
            handle.className = 'resize-handle';
            handle.tabIndex = 0;
            handle.title = table.dataset.resizeHint;
            handle.setAttribute('role', 'separator');
            handle.setAttribute('aria-orientation', 'vertical');
            handle.setAttribute('aria-label', header.textContent.trim() + ': ' + table.dataset.resizeHint);
            header.append(handle);

            handle.addEventListener('pointerdown', event => {
                if (event.button !== 0) {
                    return;
                }
                const startX = event.clientX;
                const startWidths = currentWidths();
                let moved = false;
                const onMove = moveEvent => {
                    moved = true;
                    resize(startWidths, index, startWidths[index] + moveEvent.clientX - startX);
                };
                const onEnd = () => {
                    handle.removeEventListener('pointermove', onMove);
                    if (moved) {
                        store(currentWidths());
                    }
                };
                handle.setPointerCapture(event.pointerId);
                handle.addEventListener('pointermove', onMove);
                handle.addEventListener('lostpointercapture', onEnd, {once: true});
            });

            handle.addEventListener('keydown', event => {
                const step = {ArrowLeft: -KEY_STEP, ArrowRight: KEY_STEP}[event.key];
                if (step) {
                    event.preventDefault();
                    const widths = currentWidths();
                    resize(widths, index, widths[index] + step);
                    store(currentWidths());
                }
            });

            handle.addEventListener('dblclick', reset);
        });

        const storedWidths = load();
        if (storedWidths) {
            applyWidths(storedWidths);
        }
    });
});
