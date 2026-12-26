export const ACTIVE_USER_KEY = "ajarpro_active_user_id";
export const ACCOUNT_CHANGED_EVENT = "ajarpro:account-changed";

export function getActiveUserId(): string | null {
  if (typeof window === "undefined") return null;
  try {
    return window.localStorage.getItem(ACTIVE_USER_KEY);
  } catch {
    return null;
  }
}

export function setActiveUserId(userId: string | null): void {
  if (typeof window === "undefined") return;
  try {
    const prev = window.localStorage.getItem(ACTIVE_USER_KEY);
    if (userId) {
      window.localStorage.setItem(ACTIVE_USER_KEY, userId);
    } else {
      window.localStorage.removeItem(ACTIVE_USER_KEY);
    }
    if (prev !== userId) {
      window.dispatchEvent(
        new CustomEvent(ACCOUNT_CHANGED_EVENT, {
          detail: { prevUserId: prev, nextUserId: userId },
        })
      );
    }
  } catch {
    // Abaikan error akses storage
  }
}

export function scopedKey(baseKey: string, userId?: string | null): string {
  const uid = userId ?? getActiveUserId();
  return uid ? `${baseKey}__u_${uid}` : baseKey;
}