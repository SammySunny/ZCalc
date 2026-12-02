export interface NativeInstallPrompt extends Event {
  prompt(): Promise<void | {outcome:'accepted' | 'dismissed'}>;
  userChoice: Promise<{outcome:'accepted' | 'dismissed'}>;
}

declare global {
  interface Window {
    __zcalcInstallState?: {prompt:NativeInstallPrompt | null;installed:boolean};
  }
}

export const pendingInstallPrompt=(): NativeInstallPrompt | null => window.__zcalcInstallState?.prompt ?? null;
export const installCompleted=(): boolean => window.__zcalcInstallState?.installed ?? false;

/** Una instancia del evento solo se puede usar una vez, incluso si el usuario cancela. */
export function consumeInstallPrompt(event:NativeInstallPrompt):void {
  if(window.__zcalcInstallState?.prompt===event) window.__zcalcInstallState.prompt=null;
}
