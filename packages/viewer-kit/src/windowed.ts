/**
 * Optional IntersectionObserver-based windowed surface mounting controller.
 */

export interface WindowedMountOptions {
  root?: Element | null;
  overscanViewport?: number;
  initialCount?: number;
}

export class WindowedMountController {
  private readonly observer: IntersectionObserver | null;

  constructor(
    private readonly onMount: (index: number) => void,
    options: WindowedMountOptions = {},
  ) {
    const overscan = Math.round((options.overscanViewport ?? 1.5) * 100);
    if (typeof IntersectionObserver === 'function') {
      this.observer = new IntersectionObserver(
        (entries) => {
          for (const entry of entries) {
            if (!entry.isIntersecting) continue;
            const raw = (entry.target as HTMLElement).dataset.surfaceIndex;
            if (raw === undefined) continue;
            const index = Number.parseInt(raw, 10);
            if (Number.isFinite(index)) {
              this.onMount(index);
              this.observer?.unobserve(entry.target);
            }
          }
        },
        {
          root: options.root ?? null,
          rootMargin: `${overscan}% 0px ${overscan}% 0px`,
        },
      );
    } else {
      this.observer = null;
    }
  }

  observe(element: HTMLElement, index: number, initialCount = 4): void {
    element.dataset.surfaceIndex = String(index);
    if (index < initialCount || !this.observer) {
      this.onMount(index);
      return;
    }
    this.observer.observe(element);
  }

  dispose(): void {
    this.observer?.disconnect();
  }
}
