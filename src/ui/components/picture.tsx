import { useLayoutEffect, useRef } from "react";
import { Box, type DOMElement } from "ink";
import { pictureOutput } from "../pictures/pictures.js";
import type { PicturePlace } from "../pictures/picture-output.js";
import { sixelImage, type SixelImage } from "../pictures/sixel.js";

const images = new Map<string, Promise<SixelImage>>();

/** Where an element is on the page, which starts in the top left corner of the terminal. */
function placeOf(element: DOMElement): PicturePlace {
  let top = 0, left = 0;
  for (let node: DOMElement | undefined = element; node?.yogaNode; node = node.parentNode) {
    top += node.yogaNode.getComputedTop();
    left += node.yogaNode.getComputedLeft();
  }
  return { top, left };
}

/** A picture in the middle of blank rows. Ink cannot draw it, so it is written to the terminal over the page. */
export function PictureView({ file, columns, rows }: { file: string; columns: number; rows: number }): JSX.Element {
  const box = useRef<DOMElement>(null);
  useLayoutEffect(() => {
    const terminal = pictureOutput();
    if (!terminal) return;
    let current = true;
    const key = `${file}|${columns}|${rows}`;
    if (!images.has(key)) images.set(key, sixelImage(file, columns, rows, terminal.cell));
    images.get(key)!.then((image) => {
      if (!current || !box.current) return;
      const { top, left } = placeOf(box.current);
      terminal.output.show(image, { top, left: left + Math.floor((columns - image.columns) / 2) });
    }, () => { images.delete(key); }); // A file that cannot be read leaves the rows blank. Tab still shows the meaning.
    return () => { current = false; terminal.output.hide(); };
  }, [file, columns, rows]);
  return <Box ref={box} width={columns} height={rows} />;
}
