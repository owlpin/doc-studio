/** Marks the Word preview's in-place editor, so its selections and clicks aren't treated as the preview's. */
export const EDITOR_ATTR = "data-word-editor";
/** Event the Edit menu's commands (undo, redo…) are sent to the editor with (detail: the command). */
export const EDIT_COMMAND_EVENT = "docstudio:edit-command";
/** Marks a table cell's editor inside the document editor: its events and selection are its own. */
export const CELL_EDITOR_ATTR = "data-word-cell-editor";
