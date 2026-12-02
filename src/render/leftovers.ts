// What a slide cloned from the template brings along that is the template's own sample content and
// not the deck's: tags that add-ins keep on it, and animations of shapes or paragraphs that are gone.
import { readRels, relativeTarget, resolveTarget, writeRels } from '../pptx/package.ts';
import type { ContentTypes, PptxPackage, Relationship } from '../pptx/package.ts';
import { NS, childElement, childElements, descendants, path, removeNode } from '../pptx/xml.ts';
import type { Element } from '../pptx/xml.ts';

/**
 * Takes the template's leftovers off a filled slide: the data add-ins keep on the slide and its
 * shapes (`p:custDataLst`), and the animations of shapes that are no longer on it, or of paragraphs
 * their shape no longer has. PowerPoint asks to repair a file whose animation names a shape that
 * is not there. An animation left with nothing to animate is taken out whole.
 */
export function dropLeftovers(root: Element): void {
  for (const data of descendants(root, NS.p, 'custDataLst')) removeNode(data);
  const timing = childElement(root, NS.p, 'timing');
  if (!timing) return;
  const shapes = new Map<string, Element>();
  for (const props of descendants(root, NS.p, 'cNvPr')) {
    const id = props.getAttribute('id');
    const shape = props.parentNode?.parentNode;
    if (id && shape && shape.nodeType === 1) shapes.set(id, shape as Element);
  }
  /** Whether an animation's target is on the slide: its shape, and the paragraphs it names. */
  const there = (target: Element): boolean => {
    const shape = shapes.get(target.getAttribute('spid') ?? '');
    if (!shape) return false;
    const range = path(target, [NS.p, 'txEl'], [NS.p, 'pRg']);
    if (!range) return true;
    const paragraphs = descendants(shape, NS.a, 'p').length;
    return Number(range.getAttribute('end') ?? range.getAttribute('st')) < paragraphs;
  };
  // The effect a missing target is in: the nearest step of the timeline that names a preset effect, or else the nearest step.
  for (const target of descendants(timing, NS.p, 'spTgt').filter((entry) => !there(entry))) {
    let step: Element | undefined;
    let nearest: Element | undefined;
    for (let node = target.parentNode as Element | null; node && node !== timing; node = node.parentNode as Element | null) {
      if (node.namespaceURI !== NS.p) continue;
      // A shape that starts a sequence when clicked, or that a video or a sound plays in: that sequence or that node goes.
      if (node.localName === 'seq' || node.localName === 'video' || node.localName === 'audio') {
        step = node;
        break;
      }
      if (node.localName !== 'par') continue;
      nearest ??= node;
      if (childElement(node, NS.p, 'cTn')?.hasAttribute('presetClass')) {
        step = node;
        break;
      }
    }
    const gone = step ?? nearest;
    if (gone?.parentNode) removeNode(gone);
  }
  // Steps and sequences left with nothing in them, from the inside out: a list of steps may not be
  // empty, and a sequence of clicks whose shapes are all gone is one.
  for (let removed = true; removed; ) {
    removed = false;
    for (const step of [...descendants(timing, NS.p, 'par'), ...descendants(timing, NS.p, 'seq')]) {
      const children = path(step, [NS.p, 'cTn'], [NS.p, 'childTnLst']);
      if (children && childElements(children).length === 0 && step.parentNode) {
        removeNode(step);
        removed = true;
      }
    }
  }
  // How each animated shape is built (whole, or paragraph by paragraph): for the shapes still animated.
  const animated = new Set(descendants(timing, NS.p, 'spTgt').map((target) => target.getAttribute('spid') ?? ''));
  const list = childElement(timing, NS.p, 'bldLst');
  if (list) {
    for (const build of childElements(list)) if (!animated.has(build.getAttribute('spid') ?? '')) removeNode(build);
    if (childElements(list).length === 0) removeNode(list);
  }
  if (descendants(timing, NS.p, 'spTgt').length === 0) removeNode(timing);
}

/**
 * Kinds of relationship of a slide whose part belongs to that slide alone, by the last part of
 * their type: a chart the template drew and no slot fills, and the parts of a diagram. PowerPoint
 * does not open a file in which two slides point at one of them.
 */
const ONE_SLIDE = new Set(['chart', 'chartEx', 'diagramData', 'diagramLayout', 'diagramQuickStyle', 'diagramColors', 'diagramDrawing']);
/** What such a part holds of its own and takes along when it is copied: the workbook of a chart's data, its style, its colours. A picture is shared, as every picture is. */
const WITH_ITS_PART = new Set(['package', 'oleObject', 'chartStyle', 'chartColorStyle', 'themeOverride', 'chartUserShapes']);
const kindOf = (type: string): string => type.slice(type.lastIndexOf('/') + 1);

/**
 * Gives each slide of a deck its own copy of what a slide may not share. A template slide that is
 * used twice was cloned with its relationships as they were, so both clones pointed at the template's
 * one chart part (or diagram), and PowerPoint refused the file. The first slide that points at
 * such a part keeps it, so a deck that used the template slide once is the file it always was;
 * each later slide gets a copy, as PowerPoint makes one when a person duplicates the slide.
 */
export function slideOwnParts(pkg: PptxPackage, types: ContentTypes): (rel: Relationship, slidePart: string) => Relationship {
  const taken = new Set<string>();
  /** A name no part has yet, beside the part it is a copy of: `chart1.xml` gives `chart4.xml`. */
  const freeName = (part: string): string => {
    const dot = part.lastIndexOf('.');
    const stem = (dot > part.lastIndexOf('/') ? part.slice(0, dot) : part).replace(/\d+$/, '');
    const extension = dot > part.lastIndexOf('/') ? part.slice(dot) : '';
    let number = 1;
    while (pkg.has(`${stem}${number}${extension}`)) number++;
    return `${stem}${number}${extension}`;
  };
  const copy = (part: string): string => {
    const name = freeName(part);
    pkg.write(name, pkg.read(part));
    const type = types.overrideOf(part);
    if (type) types.setOverride(name, type);
    const rels = readRels(pkg, part);
    if (rels.length > 0) {
      writeRels(
        pkg,
        name,
        rels.map((rel) => {
          if (rel.external || !WITH_ITS_PART.has(kindOf(rel.type))) return rel;
          const target = resolveTarget(part, rel.target);
          return pkg.has(target) ? { ...rel, target: relativeTarget(name, copy(target)) } : rel;
        }),
      );
    }
    return name;
  };
  return (rel, slidePart) => {
    if (rel.external || !ONE_SLIDE.has(kindOf(rel.type))) return rel;
    const target = resolveTarget(slidePart, rel.target);
    if (!pkg.has(target)) return rel;
    if (!taken.has(target)) {
      taken.add(target);
      return rel;
    }
    return { ...rel, target: relativeTarget(slidePart, copy(target)) };
  };
}

const NS_DIAGRAM = 'http://schemas.openxmlformats.org/drawingml/2006/diagram';
/**
 * Kinds of relationship of a slide that the template's sample may leave unused, by the last part of
 * their type: pictures, links, comments, add-in tags, charts, embedded files, sound and film, the
 * parts of a diagram, another slide, notes. Unused, they go with their parts; a kind not named here
 * is kept, as it was before 0.7.0.
 */
const LEFT_BEHIND = new Set(['image', 'hyperlink', 'comments', 'tags', 'chart', 'oleObject', 'package', 'audio', 'video', 'media', 'diagramData', 'diagramLayout', 'diagramQuickStyle', 'diagramColors', 'slide', 'notesSlide']);

/**
 * Whether a slide keeps a relationship that its XML does not name with an `r:` attribute: one a
 * part it shows needs all the same. A diagram's drawing is named in the diagram's data, not in the
 * slide; the drawing of an embedded object or a control is found by its kind. A relationship of a
 * kind that a template's sample may leave behind (`LEFT_BEHIND`) is not kept by this: unused, it goes.
 * `free`: the slide is a free slide, which keeps nothing of its base slide but what it shows.
 */
export function keptUnnamed(type: string, root: Element, free: boolean): boolean {
  const kind = type.slice(type.lastIndexOf('/') + 1);
  if (kind === 'diagramDrawing') return descendants(root, NS_DIAGRAM, 'relIds').length > 0;
  if (kind === 'vmlDrawing') return descendants(root, NS.p, 'oleObj').length > 0 || descendants(root, NS.p, 'control').length > 0;
  return !free && !LEFT_BEHIND.has(kind);
}
