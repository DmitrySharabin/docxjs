import { Length } from "./document/common";
import { ParagraphTab } from "./document/paragraph";

interface TabStop {
	pos: number;
	leader: string;
	style: string;
}

const defaultTab: TabStop = { pos: 0, leader: "none", style: "left" };
const maxTabs = 50;

export function computePixelToPoint(container: HTMLElement = document.body) {
	const temp = document.createElement("div");
	temp.style.width = '100pt';
	
	container.appendChild(temp);
	const result = 100 / temp.getBoundingClientRect().width;
	container.removeChild(temp);

	return result
}

/**
 * Applying a tab widens its container, and every measurement taken afterwards is
 * taken against that changed layout: inside a table cell the column grows, more
 * default stops fit into it, and the next tab grows wider still. So tabs are
 * measured against the same layout and only then applied, a round at a time: the
 * first tab of every paragraph, then the second, since it starts where the first ends.
 */
export function updateTabStops(tabs: { span: HTMLElement, stops: ParagraphTab[] }[], defaultTabSize: Length, pixelToPoint: number = 72 / 96) {
	const groups = new Map<Element, typeof tabs>();

	for (const t of tabs) {
		const p = t.span.closest("p");

		if (!groups.has(p))
			groups.set(p, []);

		groups.get(p).push(t);
	}

	const paragraphs = [...groups.values()];

	for (let i = 0; paragraphs.some(p => p[i]); i++) {
		const round = paragraphs.map(p => p[i]).filter(t => t);
		const measured = round.map(t => measureTabStop(t.span, t.stops, defaultTabSize, pixelToPoint));

		round.forEach((t, j) => measured[j] != null && applyTabStop(t.span, measured[j], pixelToPoint));
	}
}

export function updateTabStop(elem: HTMLElement, tabs: ParagraphTab[], defaultTabSize: Length, pixelToPoint: number = 72 / 96) {
	const measured = measureTabStop(elem, tabs, defaultTabSize, pixelToPoint);

	if (measured != null)
		applyTabStop(elem, measured, pixelToPoint);
}

function applyTabStop(elem: HTMLElement, { width, leader }: { width: number, leader: string }, pixelToPoint: number) {
    elem.innerHTML = "&nbsp;";
    elem.style.textDecoration = "inherit";
    // the space is part of the width: word-spacing only widens it. Rounding down keeps
    // a tab that ends at the margin from pushing past it and wrapping
    elem.style.wordSpacing = `${Math.floor(width - elem.getBoundingClientRect().width * pixelToPoint)}pt`;

    switch (leader) {
        case "dot":
        case "middleDot":
            elem.style.textDecoration = "underline";
            elem.style.textDecorationStyle = "dotted";
            break;

        case "hyphen":
        case "heavy":
        case "underscore":
            elem.style.textDecoration = "underline";
            break;
    }
}

function measureTabStop(elem: HTMLElement, tabs: ParagraphTab[], defaultTabSize: Length, pixelToPoint: number) {
    const p = elem.closest("p");

    const ebb = elem.getBoundingClientRect();
    const pbb = p.getBoundingClientRect();
    const pcs = getComputedStyle(p);

	const tabStops = tabs?.length > 0 ? tabs.map(t => ({
		pos: lengthToPoint(t.position),
		leader: t.leader,
		style: t.style
	})).sort((a, b) => a.pos - b.pos) : [defaultTab];

	const lastTab = tabStops[tabStops.length - 1];
	const pWidthPt = pbb.width * pixelToPoint;
	const size = lengthToPoint(defaultTabSize);
    let pos = lastTab.pos + size;

    if (pos < pWidthPt) {
        for (; pos < pWidthPt && tabStops.length < maxTabs; pos += size) {
            tabStops.push({ ...defaultTab, pos: pos });
        }
    }

    const marginLeft = parseFloat(pcs.marginLeft);
    const pOffset = pbb.left + marginLeft;
    const left = (ebb.left - pOffset) * pixelToPoint;
    const tab = tabStops.find(t => t.style != "clear" && t.pos > left);

    if(tab == null)
        return null;

    let width: number = 1;

    if (tab.style == "right" || tab.style == "center") {
		// the text after a tab ends at the next tab or at a line break, whichever comes first
		const tabStops = Array.from(p.querySelectorAll(`.${elem.className}, br`));
		const nextIdx = tabStops.indexOf(elem) + 1;
        const range = document.createRange();
        range.setStart(elem, 1);

		if (nextIdx < tabStops.length) {
			range.setEndBefore(tabStops[nextIdx]);
		} else {
			range.setEndAfter(p);
		}

		const mul = tab.style == "center" ? 0.5 : 1;
        const nextBB = range.getBoundingClientRect();
		// from where the tab starts: the width it has now is the one being replaced
		const offset = ebb.left + mul * nextBB.width - (pbb.left - marginLeft);

		width = tab.pos - offset * pixelToPoint;
    } else {
        width = tab.pos - left;
    }

    // a tab never reaches past the right edge of its own paragraph; without this
    // a stop meant for the page width stretches the table cell that inherited it
    return { width: Math.min(width, pWidthPt - left), leader: tab.leader };
}

function lengthToPoint(length: Length): number {
	return parseFloat(length);
}