import type { EditCommand } from "./EditCommand";

interface Entry { command: EditCommand; id: number }

export class History {
  constructor(
    private readonly canEdit: () => boolean = () => true,
    private readonly availabilityChanged?: () => void,
  ) {}

  private undoStack: Entry[] = [];
  private redoStack: Entry[] = [];

  private sequence = 0;

  /** Undo restores the previous position. A new branch never reuses its ID. */
  get position(): number {
    return this.undoStack.at(-1)?.id ?? 0;
  }

  do(command: EditCommand): void {
    if (!this.canEdit()) return;
    command.do();
    // Commands may have already painted the ribbon before the stacks changed.
    const changed = !this.undoStack.length || !!this.redoStack.length;
    this.undoStack.push({ command, id: ++this.sequence });
    this.redoStack = [];
    if (changed) this.availabilityChanged?.();
  }

  undo(): boolean {
    if (!this.canEdit()) return false;
    const entry = this.undoStack.pop();
    if (!entry) {
      return false;
    }
    entry.command.undo();
    this.redoStack.push(entry);
    if (this.redoStack.length === 1 || !this.undoStack.length) this.availabilityChanged?.();
    return true;
  }

  redo(): boolean {
    if (!this.canEdit()) return false;
    const entry = this.redoStack.pop();
    if (!entry) {
      return false;
    }
    entry.command.do();
    this.undoStack.push(entry);
    if (this.undoStack.length === 1 || !this.redoStack.length) this.availabilityChanged?.();
    return true;
  }

  clear(): void {
    this.undoStack = [];
    this.redoStack = [];
  }

  /** Independent of read-only mode, which temporarily disables undo. */
  atStart(): boolean {
    return this.undoStack.length === 0;
  }

  canUndo(): boolean {
    return this.canEdit() && this.undoStack.length > 0;
  }

  canRedo(): boolean {
    return this.canEdit() && this.redoStack.length > 0;
  }
}
