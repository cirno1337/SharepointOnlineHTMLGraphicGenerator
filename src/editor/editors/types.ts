import type { Component } from '../../core/project';

/** Shared signature of every per-component editor. */
export type OnChange = (c: Component) => void;
