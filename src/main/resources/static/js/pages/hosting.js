"use strict";

$(function () {
    $('#copyUrl').on('click', function () {
        const $icon = $(this).find('i');
        const input = document.getElementById('downloadUrl');
        const showCopied = () => $icon.removeClass('fa-copy').addClass('fa-check');

        input.select();
        if (navigator.clipboard) {
            navigator.clipboard.writeText(input.value).then(showCopied);
        } else if (document.execCommand('copy')) {
            // the clipboard API is not available without https
            showCopied();
        }
    });
});
