import { attr, localOf, nsOf, W_NS, type XmlNodeLike } from './xml.js';

// ECMA-376-4 §§14.3.1.2, 14.11.2, 14.11.6–7. Only for Transitional w:pPr.
const indents = new Map([
  ['left', 'start'],
  ['right', 'end'],
  ['leftChars', 'startChars'],
  ['rightChars', 'endChars'],
]);
const alignment = new Map([
  ['left', 'start'],
  ['right', 'end'],
]);
export const legacyDirections: ReadonlyMap<string, string> = new Map([
  ['lr', 'btLr'],
  ['tb', 'lrTb'],
  ['tbV', 'lrTbV'],
  ['lrV', 'tbLrV'],
  ['rl', 'tbRl'],
  ['rlV', 'tbRlV'],
]);

export interface CompatProfile {
  readonly aliases: boolean;
  /** Values lost before even the first raw-set can select the node. */
  readonly lostDirections: ReadonlySet<string>;
}

// Do not assume patch releases share a serializer. New entries require a native probe.
const profiles = new Map<string, CompatProfile>([
  ['1.0.166', { aliases: true, lostDirections: new Set(['tb', 'tbV', 'lrV', 'rlV']) }],
]);

export function compatProfile(version?: string): CompatProfile | undefined {
  return version ? profiles.get(version) : undefined;
}

function word(node: XmlNodeLike | null | undefined, local: string): boolean {
  return !!node && nsOf(node) === W_NS && localOf(node) === local;
}

/** Compare only: never mutate the source DOM or collapse two coexisting attributes. */
export function paragraphAlias(node: XmlNodeLike, name: string, value: string): [string, string] {
  const parent = node.parentNode;
  if (word(parent, 'pPr')) {
    if (word(node, 'ind')) {
      const target = indents.get(name);
      if (target && attr(node, target) === undefined) return [target, value];
    }
    if (name === 'val' && word(node, 'textDirection'))
      return [name, legacyDirections.get(value) ?? value];
    if (name === 'val' && word(node, 'jc')) return [name, alignment.get(value) ?? value];
  }
  if (
    name === 'val' &&
    word(node, 'tab') &&
    word(parent, 'tabs') &&
    word(parent?.parentNode, 'pPr')
  ) {
    return [name, alignment.get(value) ?? value];
  }
  return [name, value];
}
