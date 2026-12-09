export type WordTopBarControl = "undo" | "redo" | "new" | "open" | "save" | "print" | "zoom" | "locale";

export type WordTopBarOptions = Partial<Record<WordTopBarControl, boolean>>;
