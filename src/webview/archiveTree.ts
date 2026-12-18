// Folder tree for the archive browser, kept free of DOM code so that it can be
// tested in Node. Everything here is linear in the number of entries: sorting is
// done once per folder, and a filter is applied in one pass over the tree.

export interface ArchiveEntry {
  path: string;
  dir?: boolean;
  size: number;
  packed?: number | null;
  mtime?: number | string | null;
  special?: boolean | string;
}

export interface TreeNode {
  name: string;
  /** Folders: normalized path ending in "/". Files: the raw entry path, as the host knows it. */
  path: string;
  dir: boolean;
  children: Map<string, TreeNode>;
  size: number;
  files: number;
  entry?: ArchiveEntry;
  /** Lower-cased path, for the filter. */
  lower: string;
  /** Set by markMatches: the node or something under it matches the filter. */
  hit: boolean;
  /** Children in display order, sorted on first use. */
  sorted?: TreeNode[];
}

export interface Tree {
  root: TreeNode;
  /** Every node by its `path`. */
  byPath: Map<string, TreeNode>;
}

/** One visible line of the list. */
export interface Row {
  node: TreeNode;
  depth: number;
  open: boolean;
}

function newNode(name: string, path: string, dir: boolean): TreeNode {
  return { name, path, dir, children: new Map(), size: 0, files: 0, lower: path.toLowerCase(), hit: true };
}

/**
 * Build the folder tree from flat entry paths and total up sizes and file counts.
 * Children are keyed "name/" for folders and "name" for files, so a file and a
 * folder of the same name both show. A path that repeats keeps its first entry,
 * the copy the host reads. Nothing here recurses: paths can be thousands deep.
 */
export function buildTree(entries: ArchiveEntry[]): Tree {
  const root = newNode("", "", true);
  /** Every node, each after its parent, and that parent. */
  const order: TreeNode[] = [root];
  const parents: TreeNode[] = [root];
  for (const entry of entries) {
    // "./a", "/a" and "a" all land in the same folder "a/"; "a\\" is a folder too.
    const isDir = !!entry.dir || /[/\\]$/.test(entry.path);
    const parts = entry.path
      .replace(/\\/g, "/")
      .split("/")
      .filter((part) => part && part !== ".");
    let node = root;
    let path = "";
    for (let i = 0; i < parts.length; i++) {
      path += (path ? "/" : "") + parts[i];
      const file = i === parts.length - 1 && !isDir;
      const key = file ? parts[i] : parts[i] + "/";
      let child = node.children.get(key);
      if (!child) {
        // Folder paths end in "/"; a file's path is the raw entry path, as the host knows it.
        child = file ? newNode(parts[i], entry.path, false) : newNode(parts[i], path + "/", true);
        node.children.set(key, child);
        order.push(child);
        parents.push(node);
      }
      if (i === parts.length - 1 && !child.entry) child.entry = entry;
      node = child;
    }
  }
  const byPath = new Map<string, TreeNode>();
  for (const node of order) {
    if (!byPath.has(node.path)) byPath.set(node.path, node);
    node.size = node.dir ? 0 : (node.entry?.size ?? 0);
    node.files = node.dir ? 0 : 1;
  }
  // Children come after their parent in `order`, so a backward pass totals bottom-up.
  for (let i = order.length - 1; i > 0; i--) {
    parents[i].size += order[i].size;
    parents[i].files += order[i].files;
  }
  return { root, byPath };
}

const collator = new Intl.Collator(undefined, { numeric: true });

/** Folders first, then natural name order. Sorted once per folder. */
export function sortedChildren(node: TreeNode): TreeNode[] {
  return (node.sorted ??= [...node.children.values()].sort((a, b) =>
    a.dir === b.dir ? collator.compare(a.name, b.name) : a.dir ? -1 : 1,
  ));
}

/**
 * Mark the nodes to show for `filter` (lower-cased): a node shows if its path
 * contains the filter or, for a folder, if anything under it does. One pass.
 */
export function markMatches(node: TreeNode, filter: string): boolean {
  // Breadth-first order puts every node after its parent, so a backward pass
  // passes a match up from children to parents.
  const order: TreeNode[] = [node];
  const parents: TreeNode[] = [node];
  for (let i = 0; i < order.length; i++) {
    const n = order[i];
    n.hit = !filter || n.lower.includes(filter);
    for (const child of n.children.values()) {
      order.push(child);
      parents.push(n);
    }
  }
  for (let i = order.length - 1; i > 0; i--) if (order[i].hit) parents[i].hit = true;
  return node.hit;
}

/** The visible rows. While filtering, every folder with a match is open. */
export function flatten(root: TreeNode, expanded: Set<string>, filter: string): Row[] {
  const rows: Row[] = [];
  // An explicit stack instead of recursion; the rows come out in the same depth-first order.
  const stack: { children: TreeNode[]; next: number }[] = [{ children: sortedChildren(root), next: 0 }];
  while (stack.length) {
    const top = stack[stack.length - 1];
    if (top.next === top.children.length) {
      stack.pop();
      continue;
    }
    const child = top.children[top.next++];
    if (filter && !child.hit) continue;
    const open = child.dir && (!!filter || expanded.has(child.path));
    rows.push({ node: child, depth: stack.length - 1, open });
    if (open) stack.push({ children: sortedChildren(child), next: 0 });
  }
  return rows;
}

/** Raw entry paths of every file selected, directly or through a selected folder, once each. */
export function selectedFilePaths(byPath: Map<string, TreeNode>, selected: Iterable<string>): string[] {
  const out = new Set<string>();
  const stack: TreeNode[] = [];
  for (const path of selected) {
    const node = byPath.get(path);
    if (node) stack.push(node);
    while (stack.length) {
      const n = stack.pop()!;
      if (!n.dir) out.add(n.path);
      else {
        // Pushed in reverse, so files come out in the folder's own order.
        const children = [...n.children.values()];
        for (let i = children.length - 1; i >= 0; i--) stack.push(children[i]);
      }
    }
  }
  return [...out];
}
