function getNumericValue(input) {
    const val = parseFloat(input.value);
    return Number.isNaN(val) ? 0 : val;
}

function formatMoney(number) {
    return Number(number).toLocaleString(undefined, { minimumFractionDigits: 2, maximumFractionDigits: 2 });
}

function computePayrollPreview() {
    const baseInputs = Array.from(document.querySelectorAll(".earnings-base"));
    const factorInputs = Array.from(document.querySelectorAll(".earnings-factor:not(.earnings-direct)"));
    const directAddInputs = Array.from(document.querySelectorAll(".earnings-direct"));
    const deductionInputs = Array.from(document.querySelectorAll(".deduction-item"));
    if (!baseInputs.length) {
        return;
    }

    const totalBookClass = baseInputs.reduce((sum, item) => sum + getNumericValue(item), 0);
    const factorSum = factorInputs.reduce((sum, item) => sum + getNumericValue(item), 0);
    const directAdds = directAddInputs.reduce((sum, item) => sum + getNumericValue(item), 0);
    const totalEarnings = (totalBookClass * factorSum) + directAdds;
    const totalDeductions = deductionInputs.reduce((sum, item) => sum + getNumericValue(item), 0);
    const netPay = totalEarnings - totalDeductions;

    const elBook = document.getElementById("total-book-class");
    const elEarn = document.getElementById("total-earnings");
    const elDed = document.getElementById("total-deductions");
    const elNet = document.getElementById("net-pay");
    if (elBook) elBook.textContent = totalBookClass.toFixed(2);
    if (elEarn) elEarn.textContent = formatMoney(totalEarnings);
    if (elDed) elDed.textContent = formatMoney(totalDeductions);
    if (elNet) elNet.textContent = formatMoney(netPay);

    const previewEarnings = document.getElementById("preview-earnings");
    const previewDeductions = document.getElementById("preview-deductions");
    const previewNet = document.getElementById("preview-net");
    const previewSavings = document.getElementById("preview-savings");
    const previewMap = {
        "num_book_class": "preview-num-book-class",
        "lock_system": "preview-lock-system",
        "no_book_assured": "preview-no-book-assured",
        "num_ot": "preview-num-ot",
        "class_refund": "preview-class-refund",
        "rate": "preview-rate",
        "incentives": "preview-incentives",
        "nd": "preview-nd",
        "trainings": "preview-trainings",
        "duties": "preview-duties",
        "bc_penalties": "preview-bc-penalties",
        "qc": "preview-qc",
        "loan": "preview-loan",
        "canteen": "preview-canteen",
        "ttc_savings": "preview-ttc-savings",
        "ca": "preview-ca",
        "avon_pc": "preview-avon-pc",
        "others": "preview-others",
    };
    if (previewEarnings) previewEarnings.textContent = formatMoney(totalEarnings);
    if (previewDeductions) previewDeductions.textContent = formatMoney(totalDeductions);
    if (previewNet) previewNet.textContent = formatMoney(netPay);
    if (previewSavings) {
        const savingInput = document.querySelector('input[name="ttc_savings"]');
        previewSavings.textContent = formatMoney(savingInput ? getNumericValue(savingInput) : 0);
    }

    const previewTotalBookClass = document.getElementById("preview-total-book-class");
    if (previewTotalBookClass) previewTotalBookClass.textContent = formatMoney(totalBookClass);

    Object.entries(previewMap).forEach(([fieldName, targetId]) => {
        const target = document.getElementById(targetId);
        if (!target) return;
        const input = document.querySelector(`input[name="${fieldName}"]`);
        target.textContent = formatMoney(input ? getNumericValue(input) : 0);
    });
}

function bindPayslipExport() {
    const button = document.getElementById("download-payslip");
    const card = document.getElementById("payslip-card");
    const formatPicker = document.getElementById("payslip-format");
    if (!button || !card || !formatPicker || typeof html2canvas === "undefined") {
        return;
    }

    button.addEventListener("click", async () => {
        button.disabled = true;
        const prevText = button.textContent;
        button.textContent = "Generating…";
        try {
            const canvas = await html2canvas(card, {
                scale: 2,
                useCORS: true,
                allowTaint: true,
                backgroundColor: "#ffffff",
                logging: false,
                scrollX: 0,
                scrollY: -window.scrollY,
                windowHeight: card.scrollHeight,
                windowWidth: card.scrollWidth,
            });
            const selectedFormat = formatPicker.value || "png";
            const today = new Date().toISOString().split("T")[0];
            const filenameBase = `ttc-payslip-${today}`;

            if (selectedFormat === "pdf") {
                if (typeof window.jspdf === "undefined" || !window.jspdf.jsPDF) {
                    throw new Error("jsPDF library is not available.");
                }
                const { jsPDF } = window.jspdf;
                const pdf = new jsPDF({
                    orientation: canvas.width >= canvas.height ? "landscape" : "portrait",
                    unit: "px",
                    format: [canvas.width, canvas.height],
                });
                const pdfImage = canvas.toDataURL("image/png");
                pdf.addImage(pdfImage, "PNG", 0, 0, canvas.width, canvas.height);
                pdf.save(`${filenameBase}.pdf`);
                return;
            }

            const mimeType = selectedFormat === "jpeg" ? "image/jpeg" : "image/png";
            const quality = selectedFormat === "jpeg" ? 0.95 : 1.0;
            const image = canvas.toDataURL(mimeType, quality);
            const extension = selectedFormat === "jpeg" ? "jpg" : "png";
            const link = document.createElement("a");
            link.href = image;
            link.download = `${filenameBase}.${extension}`;
            document.body.appendChild(link);
            link.click();
            document.body.removeChild(link);
        } catch (err) {
            console.error("Payslip export error:", err);
            alert("Could not generate payslip file. Please save data first, then try again.");
        } finally {
            button.disabled = false;
            button.textContent = prevText;
        }
    });
}

function bindBulkPayslipPdf() {
    const button = document.getElementById("download-bond-sheets-pdf");
    const sheets = Array.from(document.querySelectorAll(".bond-sheet"));
    if (!button || !sheets.length || typeof html2canvas === "undefined") {
        return;
    }
    if (typeof window.jspdf === "undefined" || !window.jspdf.jsPDF) {
        return;
    }

    button.addEventListener("click", async () => {
        button.disabled = true;
        const oldText = button.textContent;
        button.textContent = "Building PDF…";
        const { jsPDF } = window.jspdf;
        let pdf = null;
        try {
            const today = new Date().toISOString().split("T")[0];
            for (let i = 0; i < sheets.length; i += 1) {
                const sheet = sheets[i];
                sheet.classList.add("bond-sheet--pdf-capture");
                const canvas = await html2canvas(sheet, {
                    scale: 2,
                    useCORS: true,
                    allowTaint: true,
                    backgroundColor: "#ffffff",
                    logging: false,
                    scrollX: 0,
                    scrollY: -window.scrollY,
                    windowHeight: sheet.scrollHeight,
                    windowWidth: sheet.scrollWidth,
                });
                sheet.classList.remove("bond-sheet--pdf-capture");
                const w = canvas.width;
                const h = canvas.height;
                const img = canvas.toDataURL("image/png");
                if (!pdf) {
                    pdf = new jsPDF({
                        orientation: w >= h ? "landscape" : "portrait",
                        unit: "px",
                        format: [w, h],
                    });
                } else {
                    pdf.addPage([w, h], w >= h ? "l" : "p");
                }
                pdf.addImage(img, "PNG", 0, 0, w, h);
            }
            if (pdf) {
                pdf.save(`ttc-bond-payslips-${today}.pdf`);
            }
        } catch (err) {
            console.error("Bond PDF export error:", err);
            alert("Could not build the PDF. Please try again.");
        } finally {
            document.querySelectorAll(".bond-sheet--pdf-capture").forEach((el) => el.classList.remove("bond-sheet--pdf-capture"));
            button.disabled = false;
            button.textContent = oldText;
        }
    });
}

function bindAutoDismissAlerts() {
    const alerts = Array.from(document.querySelectorAll(".app-alert[data-autodismiss]"));
    alerts.forEach((alertEl) => {
        const timeout = Number(alertEl.dataset.autodismiss) || 6000;
        if (!timeout || typeof bootstrap === "undefined") {
            return;
        }

        let dismissTimer = setTimeout(() => {
            bootstrap.Alert.getOrCreateInstance(alertEl).close();
        }, timeout);

        alertEl.addEventListener("mouseenter", () => clearTimeout(dismissTimer));
        alertEl.addEventListener("mouseleave", () => {
            dismissTimer = setTimeout(() => {
                bootstrap.Alert.getOrCreateInstance(alertEl).close();
            }, timeout);
        });
    });
}

document.addEventListener("DOMContentLoaded", () => {
    const watchedInputs = document.querySelectorAll(".earnings-base, .earnings-factor, .deduction-item");
    watchedInputs.forEach((input) => input.addEventListener("input", computePayrollPreview));
    computePayrollPreview();
    bindPayslipExport();
    bindBulkPayslipPdf();
    bindAutoDismissAlerts();
});
