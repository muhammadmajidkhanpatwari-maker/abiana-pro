/**
 * ABIANA PRO - Gmail Password Recovery Module
 * Sends password reset links via Firebase Authentication email reset.
 */

import { sendPasswordResetEmail } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js";

function mapResetError(err) {
    const code = err?.code || "";
    if (code === "auth/invalid-email") {
        return "براہ کرم درست Gmail / ای میل ایڈریس درج کریں۔";
    }
    if (code === "auth/user-not-found") {
        return "اس ای میل ایڈریس پر کوئی اکاؤنٹ موجود نہیں ہے۔";
    }
    if (code === "auth/too-many-requests") {
        return "بہت زیادہ کوششیں کی گئی ہیں، براہ کرم کچھ دیر بعد دوبارہ کوشش کریں۔";
    }
    return err?.message || "کوئی خرابی پیش آگئی، دوبارہ کوشش کریں۔";
}

function showModalAlert(elId, msg, type = "danger") {
    const el = document.getElementById(elId);
    if (!el) return;
    el.className = `alert alert-${type} py-2 small mb-3`;
    el.innerText = msg;
    el.classList.remove("d-none");
}

function hideModalAlert(elId) {
    document.getElementById(elId)?.classList.add("d-none");
}

export function initEmailPasswordRecovery({ auth, forgotBtnId, loginEmailInputId }) {
    const forgotBtn = document.getElementById(forgotBtnId);
    if (forgotBtn) {
        forgotBtn.onclick = () => {
            hideModalAlert("fpModalAlert");
            const loginEmailEl = document.getElementById(loginEmailInputId);
            const fpEmailEl = document.getElementById("fpEmailInput");
            if (fpEmailEl && loginEmailEl && loginEmailEl.value.trim()) {
                fpEmailEl.value = loginEmailEl.value.trim();
            }
            const modalEl = document.getElementById("forgotPasswordModal");
            if (modalEl) {
                const modal = new bootstrap.Modal(modalEl);
                modal.show();
            }
        };
    }

    const fpBtnSendEmailReset = document.getElementById("fpBtnSendEmailReset");
    if (fpBtnSendEmailReset) {
        fpBtnSendEmailReset.onclick = async () => {
            const email = (document.getElementById("fpEmailInput")?.value || "").trim();
            if (!email) {
                document.getElementById("fpEmailInput")?.focus();
                return showModalAlert("fpModalAlert", "براہ کرم اپنا Gmail / ای میل ایڈریس درج کریں۔", "warning");
            }
            fpBtnSendEmailReset.disabled = true;
            hideModalAlert("fpModalAlert");
            try {
                await sendPasswordResetEmail(auth, email);
                showModalAlert("fpModalAlert", `✅ پاس ورڈ ری سیٹ لنک آپ کے Gmail (${email}) پر بھیج دیا گیا ہے! براہ کرم Inbox یا Spam فولڈر چیک کریں۔`, "success");
            } catch (err) {
                console.error("FP email reset error:", err);
                showModalAlert("fpModalAlert", mapResetError(err), "danger");
            } finally {
                fpBtnSendEmailReset.disabled = false;
            }
        };
    }
}
