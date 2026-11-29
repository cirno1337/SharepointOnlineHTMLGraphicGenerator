import { LIST_RUNTIME_SOURCE as RAW } from './runtime.generated';

/** The exact inline List LiveData runtime (built by `npm run runtime:list`; a test fails on drift). */
export const LIST_RUNTIME_SOURCE: string = RAW.trim();
