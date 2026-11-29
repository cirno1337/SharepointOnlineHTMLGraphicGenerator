/** Minimal types for the jsdom package used by the List LiveData runtime tests (no @types/jsdom installed). */
declare module 'jsdom' {
  export class VirtualConsole {
    on(event: 'jsdomError', cb: (e: Error) => void): this;
  }
  export interface ConstructorOptions {
    runScripts?: 'dangerously' | 'outside-only';
    virtualConsole?: VirtualConsole;
    beforeParse?: (window: Window & typeof globalThis) => void;
  }
  export class JSDOM {
    constructor(html: string, options?: ConstructorOptions);
    readonly window: Window & typeof globalThis;
  }
}
