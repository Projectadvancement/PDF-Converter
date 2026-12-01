export const OFFLINE_UPDATE_MESSAGE =
  'You are offline — running on your saved local version.';

export const UP_TO_DATE_MESSAGE = 'You are already on the latest version.';

export type UpdateCheckOutcome = 'offline' | 'up-to-date' | 'update-ready';

export interface StandaloneEnvLike {
  matchMedia?: (query: string) => { matches: boolean };
  navigator?: { standalone?: boolean };
}

export interface ServiceWorkerLike {
  state: string;
}

export interface ServiceWorkerRegistrationLike {
  waiting?: ServiceWorkerLike | null;
  installing?: ServiceWorkerLike | null;
}

export function detectStandaloneMode(env?: StandaloneEnvLike): boolean {
  const target =
    env ??
    (typeof window !== 'undefined'
      ? (window as unknown as StandaloneEnvLike)
      : undefined);

  if (!target) return false;

  const displayModeStandalone =
    typeof target.matchMedia === 'function'
      ? Boolean(target.matchMedia('(display-mode: standalone)')?.matches)
      : false;

  const iosStandalone = target.navigator?.standalone === true;

  return displayModeStandalone || iosStandalone;
}

export function resolveUpdateCheckOutcome(params: {
  isOnline: boolean;
  registration: ServiceWorkerRegistrationLike | null | undefined;
  needRefreshSignal: boolean;
}): UpdateCheckOutcome {
  if (!params.isOnline) {
    return 'offline';
  }

  if (params.needRefreshSignal || Boolean(params.registration?.waiting)) {
    return 'update-ready';
  }

  return 'up-to-date';
}
