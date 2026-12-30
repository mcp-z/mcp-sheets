// Repeats `check` until it returns a value. `undefined` means "not yet"; a throw or a rejected check fails at once.
// No time limit: the run's kill timer bounds a stuck wait, and the printed `what` names it.
// Pass a callback on runtimes without Promise; with no callback it returns a Promise.
export type WaitForCheck<T> = () => T | undefined | PromiseLike<T | undefined>;
export type WaitForCallback<T> = (err: Error | null, value?: T) => void;

export default function waitFor<T>(what: string, check: WaitForCheck<T>): Promise<T>;
export default function waitFor<T>(what: string, check: WaitForCheck<T>, callback: WaitForCallback<T>): undefined;
export default function waitFor<T>(what: string, check: WaitForCheck<T>, callback?: WaitForCallback<T>): Promise<T> | undefined {
  if (typeof callback === 'function') return worker(what, check, callback);
  return new Promise<T>((resolve, reject) => worker(what, check, (err, value) => (err ? reject(err) : resolve(value as T))));
}

function worker<T>(what: string, check: WaitForCheck<T>, callback: WaitForCallback<T>): undefined {
  let announced = false;
  function next(value: T | undefined): void {
    if (value !== undefined) return callback(null, value);
    if (!announced) {
      announced = true;
      console.log(`    waiting for ${what}`);
    }
    setTimeout(tick, 10);
  }
  function tick(): void {
    let result: T | undefined | PromiseLike<T | undefined>;
    try {
      result = check();
    } catch (err) {
      return callback(err as Error);
    }
    if (result && typeof (result as PromiseLike<T | undefined>).then === 'function') {
      (result as PromiseLike<T | undefined>).then(next, (err: Error) => callback(err));
      return;
    }
    next(result as T | undefined);
  }
  tick();
  return undefined;
}
