/**
 * Warning collector — aggregates extraction-side and conversion-side warnings
 * for the human summary and the --json machine-readable report.
 */
export class WarningCollector {
  private readonly items: string[] = [];

  add(message: string): void {
    this.items.push(message);
  }

  addForSlide(slideNumber: number, message: string): void {
    this.items.push(`slide ${slideNumber}: ${message}`);
  }

  all(): string[] {
    return [...this.items];
  }

  get count(): number {
    return this.items.length;
  }
}
