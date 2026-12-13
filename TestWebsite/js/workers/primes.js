// Web Worker: counts primes below n off the main thread.
onmessage = e => {
  const n = e.data, sieve = new Uint8Array(n);
  let count = 0;
  for (let i = 2; i < n; i++) {
    if (!sieve[i]) { count++; for (let j = i * i; j < n; j += i) sieve[j] = 1; }
  }
  postMessage({ count });
};
