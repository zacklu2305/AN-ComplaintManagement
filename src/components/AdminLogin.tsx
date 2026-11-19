import { useEffect, useState } from 'react';
import { Lock } from 'lucide-react';
import { UI_TEXT } from '../config';
import type { AdminAuth } from '../types';
import { formatTemplate, postAdminAction } from '../utils/dataProcessing';

export const ADMIN_AUTH_STORAGE_KEY = 'woodAdminAuth';

export function readStoredAdminAuth(): {
  auth: AdminAuth | null;
  storageAvailable: boolean;
} {
  try {
    const raw = window.localStorage.getItem(ADMIN_AUTH_STORAGE_KEY);
    if (!raw) {
      return { auth: null, storageAvailable: true };
    }
    const parsed = JSON.parse(raw) as Partial<AdminAuth> | null;
    if (
      parsed &&
      typeof parsed.email === 'string' &&
      parsed.email.trim() !== '' &&
      typeof parsed.session === 'string' &&
      parsed.session.trim() !== ''
    ) {
      return {
        auth: { email: parsed.email, session: parsed.session },
        storageAvailable: true,
      };
    }
    return { auth: null, storageAvailable: true };
  } catch {
    return { auth: null, storageAvailable: false };
  }
}

export function writeStoredAdminAuth(auth: AdminAuth): boolean {
  try {
    window.localStorage.setItem(
      ADMIN_AUTH_STORAGE_KEY,
      JSON.stringify({ email: auth.email, session: auth.session })
    );
    return true;
  } catch {
    return false;
  }
}

export function clearStoredAdminAuth(): void {
  try {
    window.localStorage.removeItem(ADMIN_AUTH_STORAGE_KEY);
  } catch {
    // Ignore storage errors
  }
}

interface AdminLoginProps {
  externalError?: string | null;
  onClearExternalError?: () => void;
  onLoginSuccess: (auth: AdminAuth) => void;
}

export function AdminLogin({
  externalError,
  onClearExternalError,
  onLoginSuccess,
}: AdminLoginProps) {
  const [step, setStep] = useState<1 | 2>(1);
  const [emailInput, setEmailInput] = useState('');
  const [submittedEmail, setSubmittedEmail] = useState('');
  const [codeInput, setCodeInput] = useState('');
  const [busy, setBusy] = useState(false);
  const [resendCountdown, setResendCountdown] = useState(0);
  const [feedback, setFeedback] = useState<{
    type: 'success' | 'error';
    message: string;
  } | null>(null);

  useEffect(() => {
    if (resendCountdown <= 0) return;
    const timer = window.setInterval(() => {
      setResendCountdown((prev) => (prev <= 1 ? 0 : prev - 1));
    }, 1000);
    return () => window.clearInterval(timer);
  }, [resendCountdown]);

  const t = UI_TEXT.adminLogin;

  const handleRequestCode = async (targetEmail: string, advanceToStep2: boolean) => {
    if (busy) return;
    const normalized = targetEmail.trim().toLowerCase();
    if (!normalized) return;

    onClearExternalError?.();
    setBusy(true);
    setFeedback(null);

    try {
      const res = await postAdminAction({
        action: 'requestAdminCode',
        email: normalized,
      });

      if (res.status === 'success') {
        setSubmittedEmail(normalized);
        setResendCountdown(30);
        setFeedback({
          type: 'success',
          message: res.message || 'Verification code sent.',
        });
        if (advanceToStep2) {
          setCodeInput('');
          setStep(2);
        }
      } else {
        setFeedback({
          type: 'error',
          message:
            typeof res.message === 'string' && res.message.trim()
              ? res.message.trim()
              : t.serverUnreachable,
        });
      }
    } catch (err) {
      setFeedback({
        type: 'error',
        message: err instanceof Error ? err.message : t.serverUnreachable,
      });
    } finally {
      setBusy(false);
    }
  };

  const handleStep1Submit = (e: React.FormEvent) => {
    e.preventDefault();
    void handleRequestCode(emailInput, true);
  };

  const handleVerifyCode = async (e: React.FormEvent) => {
    e.preventDefault();
    if (busy) return;
    const cleanCode = codeInput.replace(/\D/g, '').slice(0, 6);
    if (cleanCode.length !== 6) return;

    onClearExternalError?.();
    setBusy(true);
    setFeedback(null);

    try {
      const res = await postAdminAction({
        action: 'verifyAdminCode',
        email: submittedEmail,
        token: cleanCode,
      });

      if (res.status === 'success' && res.session) {
        const finalEmail =
          typeof res.email === 'string' && res.email.trim()
            ? res.email.trim().toLowerCase()
            : submittedEmail;
        onLoginSuccess({
          email: finalEmail,
          session: String(res.session),
        });
      } else if (res.status === 'error') {
        setFeedback({
          type: 'error',
          message: res.message || 'Invalid verification code.',
        });
      } else {
        setFeedback({
          type: 'error',
          message: t.serverUnreachable,
        });
      }
    } catch (err) {
      setFeedback({
        type: 'error',
        message: err instanceof Error ? err.message : t.serverUnreachable,
      });
    } finally {
      setBusy(false);
    }
  };

  const handleCodeChange = (raw: string) => {
    setCodeInput(raw.replace(/\D/g, '').slice(0, 6));
  };

  const handleCodePaste = (e: React.ClipboardEvent<HTMLInputElement>) => {
    e.preventDefault();
    const pasted = e.clipboardData.getData('text');
    setCodeInput(pasted.replace(/\D/g, '').slice(0, 6));
  };

  const handleDifferentEmail = () => {
    if (busy) return;
    setStep(1);
    setCodeInput('');
    setFeedback(null);
    onClearExternalError?.();
  };

  return (
    <div className="mx-auto max-w-md py-6 sm:py-10">
      <section className="glass-panel p-6 sm:p-8">
        <div className="flex items-center gap-3 mb-5">
          <div className="flex h-10 w-10 shrink-0 items-center justify-center rounded-full bg-[#00227A]/10 text-[#00227A]">
            <Lock className="h-5 w-5" />
          </div>
          <div>
            <h2 className="text-[17px] font-semibold text-[#1d1d1f] tracking-[-0.01em]">
              {t.title}
            </h2>
            <p className="text-[12px] text-[#86868b]">{t.codeValidityHint}</p>
          </div>
        </div>

        {step === 1 ? (
          <form onSubmit={handleStep1Submit} autoComplete="off" className="space-y-4">
            <div className="flex flex-col gap-1.5">
              <label
                htmlFor="admin-access-id"
                className="text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] px-1"
              >
                {t.emailLabel}
              </label>
              <input
                id="admin-access-id"
                name="admin-access-id"
                type="text"
                inputMode="email"
                autoComplete="off"
                autoCorrect="off"
                autoCapitalize="off"
                spellCheck={false}
                required
                disabled={busy}
                value={emailInput}
                onChange={(e) => setEmailInput(e.target.value)}
                placeholder={t.emailPlaceholder}
                className="glass-input h-11 w-full px-3.5 text-[16px] sm:text-[13px] placeholder:text-[#86868b] disabled:opacity-60"
              />
              {feedback && feedback.type === 'error' && (
                <p
                  role="alert"
                  className="pt-1 text-[13px] leading-relaxed font-medium text-[#ff3b30]"
                >
                  {feedback.message}
                </p>
              )}
            </div>

            <button
              type="submit"
              disabled={busy || emailInput.trim() === ''}
              className="glass-btn-primary h-10 w-full px-5 text-[13px] font-medium disabled:opacity-50"
            >
              {busy ? t.sendingCodeButton : t.sendCodeButton}
            </button>
          </form>
        ) : (
          <form onSubmit={handleVerifyCode} autoComplete="off" className="space-y-4">
            <div className="text-[13px] text-[#525257] break-all">
              {submittedEmail}
            </div>

            <div className="flex flex-col gap-1.5">
              <label
                htmlFor="admin-access-pin"
                className="text-[11px] font-medium uppercase tracking-[0.04em] text-[#86868b] px-1"
              >
                {t.codeLabel}
              </label>
              <input
                id="admin-access-pin"
                name="admin-access-pin"
                type="text"
                inputMode="numeric"
                autoComplete="off"
                autoCorrect="off"
                autoCapitalize="off"
                spellCheck={false}
                maxLength={6}
                required
                disabled={busy}
                value={codeInput}
                onChange={(e) => handleCodeChange(e.target.value)}
                onPaste={handleCodePaste}
                placeholder={t.codePlaceholder}
                className="glass-input h-11 w-full px-3.5 text-[16px] sm:text-[14px] font-mono-num tracking-[0.2em] placeholder:tracking-normal placeholder:text-[#86868b] disabled:opacity-60"
              />
            </div>

            <button
              type="submit"
              disabled={busy || codeInput.length !== 6}
              className="glass-btn-primary h-10 w-full px-5 text-[13px] font-medium disabled:opacity-50"
            >
              {busy ? t.loggingInButton : t.loginButton}
            </button>

            <div className="flex flex-wrap items-center justify-between gap-2 pt-1 text-[12px]">
              <button
                type="button"
                disabled={busy || resendCountdown > 0}
                onClick={() => void handleRequestCode(submittedEmail, false)}
                className="font-medium text-[#00227A] hover:text-[#0a35a3] disabled:text-[#86868b] disabled:cursor-not-allowed transition-colors"
              >
                {resendCountdown > 0
                  ? formatTemplate(t.resendCodeCountdown, {
                      seconds: resendCountdown,
                    })
                  : t.resendCodeButton}
              </button>
              <button
                type="button"
                disabled={busy}
                onClick={handleDifferentEmail}
                className="font-medium text-[#525257] hover:text-[#1d1d1f] disabled:opacity-50 transition-colors"
              >
                {t.differentEmailButton}
              </button>
            </div>
          </form>
        )}

        {/* External auth error (e.g. session expired) */}
        {externalError && !feedback && (
          <p
            role="alert"
            className="mt-4 text-[13px] leading-relaxed font-medium text-[#ff3b30]"
          >
            {externalError}
          </p>
        )}

        {/* Server feedback under form (Step 1 errors are shown directly under the email field) */}
        {feedback && !(step === 1 && feedback.type === 'error') && (
          <p
            role={feedback.type === 'error' ? 'alert' : 'status'}
            className={`mt-4 text-[13px] leading-relaxed font-medium ${
              feedback.type === 'success' ? 'text-[#248a3d]' : 'text-[#ff3b30]'
            }`}
          >
            {feedback.message}
          </p>
        )}
      </section>
    </div>
  );
}
