export const QUOTA_KEY = "ajarpro_free_quota_v1";
export const BONUS_QUOTA_KEY = "ajarpro_bonus_quota_v1";
export const SPONSOR_COOLDOWN_KEY = "ajarpro_sponsor_cooldown_until_v1";
export const SPONSOR_DAILY_KEY = "ajarpro_sponsor_daily_v1";
export const QUOTA_EVENT = "ajarpro:quota-updated";

export const MAX_FREE_QUOTA = 3;
export const MAX_DAILY_SPONSOR_BONUS = 5;
export const SPONSOR_COOLDOWN_MS = 60_000;

export const MONETAG_DOWNLOAD_URL = "https://uplcm.com/4/12443458";
export const PRO_CHECKOUT_URL =
  "https://winme.id/jayaraya1/ajarpro-ai-smart-teaching-document-generator";

interface SponsorDailyRecord {
  date: string;
  count: number;
}

function readInt(key: string): number {
  try {
    const n = Number(localStorage.getItem(key) || "0");
    return Number.isFinite(n) ? Math.max(0, Math.floor(n)) : 0;
  } catch {
    return 0;
  }
}

function todayStr(): string {
  return new Date().toISOString().slice(0, 10);
}

function readDaily(): SponsorDailyRecord {
  const today = todayStr();
  try {
    const parsed = JSON.parse(
      localStorage.getItem(SPONSOR_DAILY_KEY) || "null"
    ) as SponsorDailyRecord | null;
    if (parsed && parsed.date === today) {
      return { date: today, count: Math.max(0, Number(parsed.count) || 0) };
    }
  } catch {
    // abaikan
  }
  return { date: today, count: 0 };
}

export function broadcastQuotaUpdate(): void {
  try {
    window.dispatchEvent(new Event(QUOTA_EVENT));
  } catch {
    // abaikan
  }
}

export function getBonusQuotaRemaining(): number {
  return readInt(BONUS_QUOTA_KEY);
}

export function getSponsorDailyCount(): number {
  return readDaily().count;
}

export function getSponsorCooldownRemainingSec(): number {
  const diff = readInt(SPONSOR_COOLDOWN_KEY) - Date.now();
  return diff > 0 ? Math.ceil(diff / 1000) : 0;
}

export function getFreeQuotaRemaining(): number {
  const baseUsed = Math.min(MAX_FREE_QUOTA, readInt(QUOTA_KEY));
  return Math.max(0, MAX_FREE_QUOTA - baseUsed) + getBonusQuotaRemaining();
}

export function openMonetagGate(): { allowed: boolean; popupOpened: boolean } {
  if (getFreeQuotaRemaining() <= 0) {
    broadcastQuotaUpdate();
    return { allowed: false, popupOpened: false };
  }
  let popupOpened = false;
  try {
    const win = window.open(
      MONETAG_DOWNLOAD_URL,
      "_blank",
      "noopener,noreferrer"
    );
    popupOpened = Boolean(win);
  } catch {
    popupOpened = false;
  }
  return { allowed: true, popupOpened };
}

export function startSponsorForQuota(): {
  ok: boolean;
  popupOpened: boolean;
  reason?: string;
} {
  const cd = getSponsorCooldownRemainingSec();
  if (cd > 0) {
    return {
      ok: false,
      popupOpened: false,
      reason: `Tunggu ${cd} detik sebelum membuka sponsor lagi.`,
    };
  }
  const daily = readDaily();
  if (daily.count >= MAX_DAILY_SPONSOR_BONUS) {
    return {
      ok: false,
      popupOpened: false,
      reason: `Batas bonus sponsor hari ini (${MAX_DAILY_SPONSOR_BONUS}x) tercapai.`,
    };
  }

  let popupOpened = false;
  try {
    const win = window.open(
      MONETAG_DOWNLOAD_URL,
      "_blank",
      "noopener,noreferrer"
    );
    popupOpened = Boolean(win);
    localStorage.setItem(
      SPONSOR_COOLDOWN_KEY,
      String(Date.now() + SPONSOR_COOLDOWN_MS)
    );
  } catch {
    popupOpened = false;
  }

  return {
    ok: true,
    popupOpened,
    reason: popupOpened
      ? undefined
      : "Tab sponsor diblokir browser. Izinkan pop-up lalu klik Buka Ulang Sponsor.",
  };
}

export function claimSponsorBonusQuota(): {
  ok: boolean;
  bonus: number;
  dailyCount: number;
  reason?: string;
} {
  const daily = readDaily();
  if (daily.count >= MAX_DAILY_SPONSOR_BONUS) {
    return {
      ok: false,
      bonus: getBonusQuotaRemaining(),
      dailyCount: daily.count,
      reason: `Batas bonus sponsor hari ini (${MAX_DAILY_SPONSOR_BONUS}x) tercapai.`,
    };
  }
  const nextBonus = getBonusQuotaRemaining() + 1;
  const nextDaily = { date: daily.date, count: daily.count + 1 };
  try {
    localStorage.setItem(BONUS_QUOTA_KEY, String(nextBonus));
    localStorage.setItem(SPONSOR_DAILY_KEY, JSON.stringify(nextDaily));
  } catch {
    // abaikan
  }
  broadcastQuotaUpdate();
  return { ok: true, bonus: nextBonus, dailyCount: nextDaily.count };
}

export function consumeFreeQuota(): boolean {
  const baseUsed = Math.min(MAX_FREE_QUOTA, readInt(QUOTA_KEY));
  if (baseUsed < MAX_FREE_QUOTA) {
    try {
      localStorage.setItem(QUOTA_KEY, String(baseUsed + 1));
    } catch {
      // abaikan
    }
    broadcastQuotaUpdate();
    return true;
  }

  const bonus = getBonusQuotaRemaining();
  if (bonus > 0) {
    try {
      localStorage.setItem(BONUS_QUOTA_KEY, String(bonus - 1));
    } catch {
      // abaikan
    }
    broadcastQuotaUpdate();
    return true;
  }

  broadcastQuotaUpdate();
  return false;
}