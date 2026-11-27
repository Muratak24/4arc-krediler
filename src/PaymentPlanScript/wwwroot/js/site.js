(function () {
    "use strict";

    var form = document.getElementById("script-form");
    var errorBox = document.getElementById("error-box");

    var showError = function (message) {
        errorBox.textContent = message;
        errorBox.classList.remove("d-none");
    };

    if (form) {
        form.addEventListener("submit", function (event) {
            var input = document.getElementById("ExcelFile");
            var file = input.files && input.files[0];
            var maxBytes = Number(form.dataset.maxBytes);

            if (file && !file.name.toLowerCase().endsWith(".xlsx")) {
                event.preventDefault();
                showError("Yalnız .xlsx uzantılı Excel dosyası yüklenebilir.");
                return;
            }

            if (file && file.size > maxBytes) {
                event.preventDefault();
                showError("Dosya en fazla " + form.dataset.maxMb + " MB olabilir.");
                return;
            }

            document.getElementById("generate-button").disabled = true;
        });
    }

    var card = document.getElementById("script-card");
    if (!card) {
        return;
    }

    // Script sunucudan UTF-8 baytları olarak (base64) gelir; indirme bu baytları olduğu gibi yazar. Ekrandaki metinden
    // indirilmez: tarayıcı satır sonlarını değiştirebilir, script'in CRLF satır sonları korunmalı.
    var bytes = (function () {
        var binary = atob(card.dataset.script);
        var result = new Uint8Array(binary.length);
        for (var i = 0; i < binary.length; i++) {
            result[i] = binary.charCodeAt(i);
        }
        return result;
    })();
    var text = new TextDecoder("utf-8").decode(bytes);

    var flash = function (button, label) {
        var original = button.textContent;
        button.textContent = label;
        setTimeout(function () { button.textContent = original; }, 1500);
    };

    var copyFallback = function () {
        var area = document.createElement("textarea");
        area.value = text;
        area.setAttribute("readonly", "");
        area.style.position = "fixed";
        area.style.opacity = "0";
        document.body.appendChild(area);
        area.select();
        var ok = document.execCommand("copy");
        document.body.removeChild(area);
        return ok;
    };

    document.getElementById("copy-button").addEventListener("click", function (event) {
        var button = event.currentTarget;
        // Panoya yazma API'si yalnız HTTPS/localhost'ta var; http://MAKINE-ADI:8080'de eski yönteme düşülür.
        if (navigator.clipboard && window.isSecureContext) {
            navigator.clipboard.writeText(text).then(
                function () { flash(button, "Kopyalandı"); },
                function () { flash(button, copyFallback() ? "Kopyalandı" : "Kopyalanamadı"); });
        } else {
            flash(button, copyFallback() ? "Kopyalandı" : "Kopyalanamadı");
        }
    });

    document.getElementById("download-button").addEventListener("click", function () {
        var blob = new Blob([bytes], { type: "application/sql" });
        var url = URL.createObjectURL(blob);
        var anchor = document.createElement("a");
        anchor.href = url;
        anchor.download = card.dataset.fileName || "odeme-plani.sql";
        document.body.appendChild(anchor);
        anchor.click();
        document.body.removeChild(anchor);
        setTimeout(function () { URL.revokeObjectURL(url); }, 1000);
    });
})();
