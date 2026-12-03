import { Fragment, type Node as PmNode, type NodeType, Slice } from "@tiptap/pm/model";

/**
 * Pasted or dropped content for an editor that holds one paragraph: its paragraphs one after the
 * other as inline content, a line break (`br`) between them.
 */
export function asLines(slice: Slice, br: NodeType | undefined): Slice {
  if (!slice.content.firstChild?.isBlock && !slice.content.lastChild?.isBlock) return slice;
  const inline: PmNode[] = [];
  let blocks = 0;
  slice.content.forEach((node) => {
    if (!node.isBlock) return void inline.push(node);
    if (blocks++ && br) inline.push(br.create());
    node.forEach((child) => inline.push(child));
  });
  return new Slice(Fragment.from(inline), 0, 0);
}
