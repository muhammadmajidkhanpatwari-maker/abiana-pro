/**
 * ABIANA PRO - Shared Phone Number Verification & Password Recovery Module
 * Uses Firebase Phone Auth (SMS OTP) + Email Password Reset
 */

import {
    RecaptchaVerifier,
    PhoneAuthProvider,
    linkWithCredential,
    updatePhoneNumber,
    signInWithPhoneNumber,
    updatePassword,
    sendPasswordResetEmail,
    signOut
} from "https://www.gstatic.com/firebasejs/10.12.2/firebase-auth.js";
import { doc, setDoc } from "https://www.gstatic.com/firebasejs/10.12.2/firebase-firestore.js";

export function normalizePhoneNumber(raw) {
    if (!raw) return "";
    let cleaned = String(raw).trim().replace(/[\s\-()]/g, "");
    if (/^03\d{9}$/.test(cleaned)) {
        return "+92" + cleaned.slice(1);
    }
    if (/^923\d{9}$/.test(cleaned)) {
        return "+" + cleaned;
    }
    if (/^\+\d{10,15}$/.test(cleaned)) {
        return cleaned;
    }
    return "";
}

function mapPhoneAuthError(err) {
    const code = err?.code || "";
    if (code === "auth/invalid-phone-number") {
        return "درست موبائل نمبر درج کریں (مثلاً 03001234567 یا +923001234567)۔";
    }
    if (code === "auth/missing-phone-number") {
        return "موبائل نمبر درج کرنا لازمی ہے۔";
    }
    if (code === "auth/invalid-verification-code") {
        return "درج کیا گیا SMS کوڈ غلط ہے، براہ کرم درست 6 ہندسوں کا کوڈ لکھیں۔";
    }
    if (code === "auth/code-expired") {
        return "کوڈ کی میعاد ختم ہو گئی ہے، دوبارہ کوڈ بھیجیں۔";
    }
    if (code === "auth/credential-already-in-use") {
        return "یہ موبائل نمبر پہلے سے کسی دوسرے اکاؤنٹ کے ساتھ منسلک ہے۔";
    }
    if (code === "auth/operation-not-allowed" || code === "auth/billing-not-enabled") {
        return "Firebase Console میں Phone Authentication (SMS) فعال نہیں ہے — براہ کرم Firebase Authentication > Sign-in method میں Phone آن کریں، یا فی الحال Gmail لنک کے ذریعے پاس ورڈ ری سیٹ کریں۔";
    }
    if (code === "auth/unauthorized-domain") {
        return "یہ ڈومین Firebase Authorized Domains میں شامل نہیں ہے۔";
    }
    if (code === "auth/too-many-requests") {
        return "بہت زیادہ کوششیں کی گئی ہیں، براہ کرم کچھ دیر بعد دوبارہ کوشش کریں۔";
    }
    if (code === "auth/requires-recent-login") {
        return "سیکیورٹی کے لیے براہ کرم ایک بار Sign Out کر کے دوبارہ لاگ ان ہوں اور پھر نمبر تبدیل کریں۔";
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

export function updateVerifyPhoneButtonUI(btnEl, user, savedPhone = "") {
    if (!btnEl) return;
    const phone = user?.phoneNumber || savedPhone || "";
    if (phone) {
        btnEl.innerText = `✅ ${phone}`;
        btnEl.className = "btn btn-success btn-sm fw-bold px-2 py-1 text-white";
        btnEl.title = `تصدیق شدہ نمبر: ${phone} (تبدیل کرنے کے لیے کلک کریں)`;
    } else {
        btnEl.innerText = "📱 Verify Phone";
        btnEl.className = "btn btn-warning btn-sm fw-bold px-2 py-1 text-dark";
        btnEl.title = "فون نمبر ویریفائی کریں";
    }
}

export function initPhoneAndRecovery({
    auth,
    db,
    verifyBtnId,
    forgotBtnId,
    loginEmailInputId,
    onLoginScreenMessage,
    onRecoveryStateChange
}) {
    let verifyRecaptcha = null;
    let verifyVerificationId = null;
    let verifyTargetPhone = "";

    let fpRecaptcha = null;
    let fpConfirmationResult = null;

    const resetVerifyRecaptcha = () => {
        if (verifyRecaptcha) {
            try { verifyRecaptcha.clear(); } catch (e) {}
            verifyRecaptcha = null;
        }
        const box = document.getElementById("verifyPhoneRecaptcha");
        if (box) box.innerHTML = "";
    };

    const resetFpRecaptcha = () => {
        if (fpRecaptcha) {
            try { fpRecaptcha.clear(); } catch (e) {}
            fpRecaptcha = null;
        }
        const box = document.getElementById("fpRecaptchaContainer");
        if (box) box.innerHTML = "";
    };

    // 1. Open Verify Phone Modal (when logged in)
    const verifyBtn = document.getElementById(verifyBtnId);
    if (verifyBtn) {
        verifyBtn.onclick = () => {
            if (!auth.currentUser) return;
            hideModalAlert("verifyPhoneAlert");
            document.getElementById("verifyOtpStepBox")?.classList.add("d-none");
            const phoneInput = document.getElementById("verifyPhoneInput");
            const otpInput = document.getElementById("verifyOtpCodeInput");
            if (phoneInput) phoneInput.value = auth.currentUser.phoneNumber || "";
            if (otpInput) otpInput.value = "";
            verifyVerificationId = null;
            resetVerifyRecaptcha();
            const modal = new bootstrap.Modal(document.getElementById("verifyPhoneModal"));
            modal.show();
        };
    }

    // Send OTP to verify phone
    const btnSendPhoneOtp = document.getElementById("btnSendPhoneOtp");
    if (btnSendPhoneOtp) {
        btnSendPhoneOtp.onclick = async () => {
            if (!auth.currentUser) {
                return showModalAlert("verifyPhoneAlert", "پہلے لاگ ان ہونا ضروری ہے۔", "danger");
            }
            const rawPhone = document.getElementById("verifyPhoneInput")?.value || "";
            const phone = normalizePhoneNumber(rawPhone);
            if (!phone) {
                return showModalAlert("verifyPhoneAlert", "درست موبائل نمبر درج کریں مثلاً 03001234567 یا +923001234567", "warning");
            }

            btnSendPhoneOtp.disabled = true;
            hideModalAlert("verifyPhoneAlert");
            try {
                resetVerifyRecaptcha();
                verifyRecaptcha = new RecaptchaVerifier(auth, "verifyPhoneRecaptcha", {
                    size: "invisible"
                });
                const provider = new PhoneAuthProvider(auth);
                verifyVerificationId = await provider.verifyPhoneNumber(phone, verifyRecaptcha);
                verifyTargetPhone = phone;
                document.getElementById("verifyOtpStepBox")?.classList.remove("d-none");
                document.getElementById("verifyOtpCodeInput")?.focus();
                showModalAlert("verifyPhoneAlert", `✅ SMS کوڈ ${phone} پر بھیج دیا گیا ہے! موصول ہونے والا 6 ہندسوں کا کوڈ نیچے درج کریں۔`, "success");
            } catch (err) {
                console.error("Verify phone send error:", err);
                resetVerifyRecaptcha();
                showModalAlert("verifyPhoneAlert", mapPhoneAuthError(err), "danger");
            } finally {
                btnSendPhoneOtp.disabled = false;
            }
        };
    }

    // Confirm OTP & link phone number to user account
    const btnConfirmPhoneOtp = document.getElementById("btnConfirmPhoneOtp");
    if (btnConfirmPhoneOtp) {
        btnConfirmPhoneOtp.onclick = async () => {
            if (!auth.currentUser || !verifyVerificationId) {
                return showModalAlert("verifyPhoneAlert", "پہلے SMS کوڈ حاصل کریں۔", "warning");
            }
            const code = (document.getElementById("verifyOtpCodeInput")?.value || "").trim();
            if (!/^\d{6}$/.test(code)) {
                return showModalAlert("verifyPhoneAlert", "براہ کرم 6 ہندسوں کا درست SMS کوڈ درج کریں۔", "warning");
            }

            btnConfirmPhoneOtp.disabled = true;
            hideModalAlert("verifyPhoneAlert");
            try {
                const credential = PhoneAuthProvider.credential(verifyVerificationId, code);
                const hasPhone = auth.currentUser.providerData.some(p => p.providerId === "phone");
                if (hasPhone) {
                    await updatePhoneNumber(auth.currentUser, credential);
                } else {
                    try {
                        await linkWithCredential(auth.currentUser, credential);
                    } catch (linkErr) {
                        if (linkErr?.code === "auth/provider-already-linked") {
                            await updatePhoneNumber(auth.currentUser, credential);
                        } else {
                            throw linkErr;
                        }
                    }
                }

                await setDoc(doc(db, "users", auth.currentUser.uid), {
                    phoneNumber: verifyTargetPhone,
                    phoneVerified: true,
                    updatedAt: new Date().toISOString()
                }, { merge: true });

                localStorage.setItem(`abiana_user_phone_${auth.currentUser.uid}`, verifyTargetPhone);
                updateVerifyPhoneButtonUI(verifyBtn, auth.currentUser, verifyTargetPhone);

                showModalAlert("verifyPhoneAlert", `✅ آپ کا فون نمبر (${verifyTargetPhone}) کامیابی سے ویریفائی ہو گیا ہے!`, "success");
                setTimeout(() => {
                    const modalEl = document.getElementById("verifyPhoneModal");
                    const modal = modalEl ? bootstrap.Modal.getInstance(modalEl) : null;
                    if (modal) modal.hide();
                }, 1400);
            } catch (err) {
                console.error("Verify phone confirm error:", err);
                showModalAlert("verifyPhoneAlert", mapPhoneAuthError(err), "danger");
            } finally {
                btnConfirmPhoneOtp.disabled = false;
            }
        };
    }

    // 2. Open Forgot Password Recovery Modal (Phone SMS + Gmail)
    const forgotBtn = document.getElementById(forgotBtnId);
    if (forgotBtn) {
        forgotBtn.onclick = () => {
            hideModalAlert("fpModalAlert");
            document.getElementById("fpPhoneStep2")?.classList.add("d-none");
            const loginEmailEl = document.getElementById(loginEmailInputId);
            const fpEmailEl = document.getElementById("fpEmailInput");
            if (fpEmailEl && loginEmailEl && loginEmailEl.value.trim()) {
                fpEmailEl.value = loginEmailEl.value.trim();
            }
            const otpEl = document.getElementById("fpOtpInput");
            const newPwdEl = document.getElementById("fpNewPasswordInput");
            if (otpEl) otpEl.value = "";
            if (newPwdEl) newPwdEl.value = "";
            fpConfirmationResult = null;
            resetFpRecaptcha();
            const modal = new bootstrap.Modal(document.getElementById("forgotPasswordModal"));
            modal.show();
        };
    }

    // Send Forgot Password SMS OTP
    const fpBtnSendOtp = document.getElementById("fpBtnSendOtp");
    if (fpBtnSendOtp) {
        fpBtnSendOtp.onclick = async () => {
            const rawPhone = document.getElementById("fpPhoneInput")?.value || "";
            const phone = normalizePhoneNumber(rawPhone);
            if (!phone) {
                return showModalAlert("fpModalAlert", "درست موبائل نمبر درج کریں مثلاً 03001234567 یا +923001234567", "warning");
            }

            fpBtnSendOtp.disabled = true;
            hideModalAlert("fpModalAlert");
            try {
                resetFpRecaptcha();
                fpRecaptcha = new RecaptchaVerifier(auth, "fpRecaptchaContainer", {
                    size: "invisible"
                });
                fpConfirmationResult = await signInWithPhoneNumber(auth, phone, fpRecaptcha);
                document.getElementById("fpPhoneStep2")?.classList.remove("d-none");
                document.getElementById("fpOtpInput")?.focus();
                showModalAlert("fpModalAlert", `✅ SMS کوڈ ${phone} پر بھیج دیا گیا ہے! کوڈ اور نیا پاس ورڈ درج کریں۔`, "success");
            } catch (err) {
                console.error("FP phone send error:", err);
                resetFpRecaptcha();
                showModalAlert("fpModalAlert", mapPhoneAuthError(err), "danger");
            } finally {
                fpBtnSendOtp.disabled = false;
            }
        };
    }

    // Verify OTP and Reset Password
    const fpBtnVerifyReset = document.getElementById("fpBtnVerifyReset");
    if (fpBtnVerifyReset) {
        fpBtnVerifyReset.onclick = async () => {
            if (!fpConfirmationResult) {
                return showModalAlert("fpModalAlert", "پہلے موبائل نمبر پر SMS کوڈ بھیجیں۔", "warning");
            }
            const code = (document.getElementById("fpOtpInput")?.value || "").trim();
            const newPwd = document.getElementById("fpNewPasswordInput")?.value || "";
            if (!/^\d{6}$/.test(code)) {
                return showModalAlert("fpModalAlert", "براہ کرم 6 ہندسوں کا درست SMS کوڈ درج کریں۔", "warning");
            }
            if (newPwd.length < 6) {
                return showModalAlert("fpModalAlert", "نیا پاس ورڈ کم از کم 6 ہندسوں کا ہونا چاہیے۔", "warning");
            }

            fpBtnVerifyReset.disabled = true;
            hideModalAlert("fpModalAlert");
            if (onRecoveryStateChange) onRecoveryStateChange(true);
            try {
                const userCred = await fpConfirmationResult.confirm(code);
                const recoveredEmail = userCred.user?.email || "";

                if (!recoveredEmail) {
                    await signOut(auth);
                    if (onRecoveryStateChange) onRecoveryStateChange(false);
                    return showModalAlert("fpModalAlert", "⚠️ یہ موبائل نمبر کسی اکاؤنٹ پر Verify نہیں ہوا تھا۔ پہلے Gmail سے لاگ ان کر کے Verify Phone کریں یا 'Gmail لنک سے' ٹیب استعمال کریں۔", "warning");
                }

                await updatePassword(userCred.user, newPwd);
                await signOut(auth);
                if (onRecoveryStateChange) onRecoveryStateChange(false);

                const loginEmailEl = document.getElementById(loginEmailInputId);
                if (loginEmailEl && recoveredEmail) loginEmailEl.value = recoveredEmail;

                const modalEl = document.getElementById("forgotPasswordModal");
                const modal = modalEl ? bootstrap.Modal.getInstance(modalEl) : null;
                if (modal) modal.hide();

                if (onLoginScreenMessage) {
                    onLoginScreenMessage(`✅ پاس ورڈ کامیابی سے تبدیل ہو گیا ہے! اب اپنا نیا پاس ورڈ درج کر کے لاگ ان کریں۔`, "success");
                }
            } catch (err) {
                console.error("FP verify/reset error:", err);
                if (onRecoveryStateChange) onRecoveryStateChange(false);
                showModalAlert("fpModalAlert", mapPhoneAuthError(err), "danger");
            } finally {
                fpBtnVerifyReset.disabled = false;
            }
        };
    }

    // Fallback Tab 2: Send Gmail Reset Link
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
                showModalAlert("fpModalAlert", mapPhoneAuthError(err), "danger");
            } finally {
                fpBtnSendEmailReset.disabled = false;
            }
        };
    }
}
