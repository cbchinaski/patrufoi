/// <reference types="vite/client" />
import type { PatruFoiApi } from '@shared/types';

declare global {
  interface Window {
    patrufoi: PatruFoiApi;
  }
}

export {};
