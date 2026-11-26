import { DocumentStore } from "./document-store";

/** The workspace shared by every tool in the eve server process. */
let shared: DocumentStore | undefined;
export function store(): DocumentStore {
  return (shared ??= new DocumentStore());
}
