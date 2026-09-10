// Coalesce concurrent probes; failures are never cached. Explicit diagnostics
// bypass settled results, while joining an already-running fresh probe.
export function cachedProbe(probe, ttlMs = 15000, now = Date.now) {
  let pending, value, expires = 0;
  return function read({ fresh = false } = {}) {
    if (pending) return pending;
    if (!fresh && now() < expires) return Promise.resolve(value);
    pending = Promise.resolve().then(probe).then(result => {
      value = result;
      expires = now() + ttlMs;
      return result;
    }, error => {
      expires = 0;
      throw error;
    }).finally(() => { pending = undefined; });
    return pending;
  };
}
