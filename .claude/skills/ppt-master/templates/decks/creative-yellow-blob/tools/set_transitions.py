#!/usr/bin/env python3
"""
PPT Master - Set Slide Transitions By Name

Writes <p:transition> into each slide of a .pptx. The COM EntryEffect numbers above 3800
are undocumented in the effects skill, and guessing them is forbidden, so the element is
written by name instead; PowerPoint reads <p:fade/> back as 3849 and <p:push dir="l"/> as
3853. A slide whose transition is a Morph (it lives inside <mc:AlternateContent>) is left
untouched, because overwriting one turns a morph pair into a black frame in the exported
video.

Usage:
    python3 set_transitions.py <in.pptx> <out.pptx> [options]

Examples:
    python3 set_transitions.py deck.pptx deck_tr.pptx --push 3,5,10
    python3 set_transitions.py deck.pptx deck_tr.pptx --push 2 --push-speed slow --fade-speed med

Options:
    --push        1-based slide numbers that get a push instead of a fade (default: none)
    --dir         push direction: l r u d (default l - the new slide comes in from the right)
    --fade-speed  fast | med | slow (default fast)
    --push-speed  fast | med | slow (default med)

Dependencies:
    python-pptx, lxml
"""

import argparse
import sys
from typing import List, Set

from lxml import etree
from pptx import Presentation

P_NS = "http://schemas.openxmlformats.org/presentationml/2006/main"
SPEEDS = ("fast", "med", "slow")


def set_transitions(
    source: str,
    output: str,
    push_slides: Set[int],
    direction: str = "l",
    fade_speed: str = "fast",
    push_speed: str = "med",
) -> List[str]:
    """Set every slide's transition and return one report line per slide."""
    presentation = Presentation(source)
    report: List[str] = []

    for index, slide in enumerate(presentation.slides, 1):
        sld = slide._element
        existing = [e for e in sld if etree.QName(e).localname in ("transition", "AlternateContent")]
        if any(b"morph" in etree.tostring(e) for e in existing):
            report.append(f"{index:2d}  morph kept")
            continue
        for element in existing:
            sld.remove(element)

        is_push = index in push_slides
        kind = "push" if is_push else "fade"
        transition = etree.SubElement(sld, f"{{{P_NS}}}transition")
        transition.set("spd", push_speed if is_push else fade_speed)
        transition.set("advClick", "1")
        child = etree.SubElement(transition, f"{{{P_NS}}}{kind}")
        if is_push:
            child.set("dir", direction)

        timing = sld.find(f"{{{P_NS}}}timing")          # order inside <p:sld>: cSld, clrMapOvr, transition, timing
        if timing is not None:
            sld.remove(transition)
            timing.addprevious(transition)
        report.append(f"{index:2d}  {kind} {transition.get('spd')}")

    presentation.save(output)
    return report


def parse_slides(text: str) -> Set[int]:
    if not text:
        return set()
    try:
        numbers = {int(part) for part in text.split(",") if part.strip()}
    except ValueError:
        raise argparse.ArgumentTypeError("--push takes 1-based slide numbers, e.g. 3,5,10")
    if any(n < 1 for n in numbers):
        raise argparse.ArgumentTypeError("--push slide numbers start at 1")
    return numbers


def main() -> int:
    parser = argparse.ArgumentParser(description="Write slide transitions by element name, keeping Morph slides.")
    parser.add_argument("source")
    parser.add_argument("output")
    parser.add_argument("--push", type=parse_slides, default=set(), help="slides that push instead of fade")
    parser.add_argument("--dir", default="l", choices=("l", "r", "u", "d"))
    parser.add_argument("--fade-speed", default="fast", choices=SPEEDS)
    parser.add_argument("--push-speed", default="med", choices=SPEEDS)
    args = parser.parse_args()

    for line in set_transitions(args.source, args.output, args.push, args.dir, args.fade_speed, args.push_speed):
        print(line)
    print("->", args.output)
    return 0


if __name__ == "__main__":
    sys.exit(main())
