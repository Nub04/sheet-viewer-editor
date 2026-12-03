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

/** Build the folder tree from flat entry paths and total up sizes and file counts. */
export function buildTree(entries: ArchiveEntry[]): Tree {
  const root = newNode("", "", true);
  for (const entry of entries) {
    // "./a", "/a" and "a" all land in the same folder "a/".
    const parts = entry.path
      .replace(/\\/g, "/")
      .split("/")
      .filter((part) => part && part !== ".");
    let node = root;
    let path = "";
    for (let i = 0; i < parts.length; i++) {
      path += (path ? "/" : "") + parts[i];
      const last = i === parts.length - 1;
      let child = node.children.get(parts[i]);
      if (!child) {
        // Folder paths end in "/", file paths are replaced by the raw entry path below.
        child = newNode(parts[i], path + (last && !entry.dir ? "" : "/"), !last || !!entry.dir);
        node.children.set(parts[i], child);
      }
      if (last) {
        child.entry = entry;
        if (!entry.dir) {
          child.path = entry.path;
          child.lower = entry.path.toLowerCase();
        }
      }
      node = child;
    }
  }
  const byPath = new Map<string, TreeNode>();
  const total = (node: TreeNode): void => {
    byPath.set(node.path, node);
    if (!node.dir) {
      node.size = node.entry?.size ?? 0;
      node.files = 1;
      return;
    }
    node.size = 0;
    node.files = 0;
    for (const child of node.children.values()) {
      total(child);
      node.size += child.size;
      node.files += child.files;
    }
  };
  total(root);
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
  let hit = !filter || node.lower.includes(filter);
  for (const child of node.children.values()) {
    if (markMatches(child, filter)) hit = true;
  }
  node.hit = hit;
  return hit;
}

/** The visible rows. While filtering, every folder with a match is open. */
export function flatten(root: TreeNode, expanded: Set<string>, filter: string): Row[] {
  const rows: Row[] = [];
  const walk = (node: TreeNode, depth: number) => {
    for (const child of sortedChildren(node)) {
      if (filter && !child.hit) continue;
      const open = child.dir && (!!filter || expanded.has(child.path));
      rows.push({ node: child, depth, open });
      if (open) walk(child, depth + 1);
    }
  };
  walk(root, 0);
  return rows;
}

/** Raw entry paths of every file selected, directly or through a selected folder, once each. */
export function selectedFilePaths(byPath: Map<string, TreeNode>, selected: Iterable<string>): string[] {
  const out = new Set<string>();
  const add = (node: TreeNode) => {
    if (!node.dir) {
      out.add(node.path);
      return;
    }
    for (const child of node.children.values()) add(child);
  };
  for (const path of selected) {
    const node = byPath.get(path);
    if (node) add(node);
  }
  return [...out];
}
