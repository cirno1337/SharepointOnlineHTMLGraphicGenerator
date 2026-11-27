/** The only parts of the Chrome extension API this extension uses (kept minimal on purpose; no @types/chrome dependency). */
declare namespace chrome {
  namespace tabs {
    interface Tab {
      id?: number;
      url?: string;
    }
    function query(q: { active: boolean; currentWindow: boolean }): Promise<Tab[]>;
    function get(tabId: number): Promise<Tab>;
  }
  namespace scripting {
    interface InjectionResult<T> {
      result?: T;
    }
    function executeScript<A extends unknown[], T>(injection: { target: { tabId: number }; func: (...args: A) => T | Promise<T>; args: A; world?: 'ISOLATED' | 'MAIN' }): Promise<InjectionResult<T>[]>;
  }
  namespace runtime {
    const id: string;
    interface MessageSender {
      id?: string;
      url?: string;
    }
    const onMessage: {
      addListener(cb: (message: unknown, sender: MessageSender, sendResponse: (r: unknown) => void) => boolean | void): void;
    };
    function getURL(path: string): string;
    function sendMessage(message: unknown): Promise<unknown>;
  }
}
