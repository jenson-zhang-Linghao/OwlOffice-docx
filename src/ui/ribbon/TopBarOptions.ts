export type WordTopBarControl = "undo" | "redo" | "new" | "open" | "save" | "saveAs" | "print" | "zoom" | "locale";

export type WordTopBarOptions = Partial<Record<Exclude<WordTopBarControl, "zoom">, boolean>> & {
  /** @deprecated Zoom is now on the status bar. This option is ignored. */
  zoom?: boolean;
};
