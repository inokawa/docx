/**
 * The paragraphs of a footnote or endnote, the first of which starts with the note's number.
 *
 * @module
 */
import { Paragraph } from "@file/paragraph";
import { createParagraphStyle } from "@file/paragraph/formatting/style";
import type { Run } from "@file/paragraph/run";
import type { Table } from "@file/table";
import { type BaseXmlComponent, type IContext, type IXmlableObject, XmlComponent, elementOf } from "@file/xml-components";

/**
 * A paragraph of a footnote or endnote, written in the style of the note's text, unless it has a style of its own, and,
 * when it is the first, with the run that shows the note's number before its content.
 *
 * They are added to what the paragraph is written as, rather than to the paragraph, so a paragraph in more than one
 * note, such as the notes of two documents, or two notes with the same content, has one number in each.
 *
 * @internal
 */
export class NoteParagraph extends XmlComponent {
    /**
     * @param paragraph - The note's paragraph, which may be from another copy of docx
     * @param style - The style of the note's text, which separators don't have
     * @param mark - The run that shows the note's number, in the note's first paragraph
     */
    public constructor(
        private readonly paragraph: BaseXmlComponent,
        private readonly style: string | undefined,
        private readonly mark: Run | undefined,
    ) {
        super("w:p");
    }

    public override prepForXml(context: IContext): IXmlableObject | undefined {
        const content: unknown = this.paragraph.prepForXml(context)!["w:p"];
        // A paragraph is written as its properties and content, or, with neither, as an empty object
        const children: readonly IXmlableObject[] = Array.isArray(content) ? content : [];
        const index = children.length > 0 && "w:pPr" in children[0] ? 1 : 0;
        const written: unknown = index === 1 ? children[0]["w:pPr"] : undefined;
        const properties: readonly IXmlableObject[] = Array.isArray(written) ? written : [];
        const styled =
            this.style === undefined || properties.some((property) => "w:pStyle" in property)
                ? properties
                : [createParagraphStyle(this.style).prepForXml(context)!, ...properties];
        // The number goes after the paragraph's properties, as its first run
        return {
            "w:p": [
                ...(styled.length > 0 ? [{ "w:pPr": styled }] : []),
                ...(this.mark ? [this.mark.prepForXml(context)!] : []),
                ...children.slice(index),
            ],
        };
    }
}

/**
 * A footnote's or endnote's content, with the run that shows the note's number at its start: in its first paragraph,
 * or, when it starts with something else, such as a table, in a paragraph of its own before it. The number is in a
 * paragraph, as a run can't be in a table, as pandoc writes such a note. Its paragraphs are in the style given, unless
 * they have one of their own, and its tables are kept as they are.
 *
 * Its paragraphs are known by their element rather than their class, so one from another copy of docx gets the number
 * and the style too.
 *
 * @internal
 */
export const noteContent = (children: readonly (Paragraph | Table)[], style: string | undefined, mark: Run): readonly XmlComponent[] => {
    if (children.length === 0) {
        return [];
    }
    const content = elementOf(children[0]) === "w:p" ? children : [new Paragraph({}), ...children];
    return content.map((child, index) =>
        elementOf(child) === "w:p" ? new NoteParagraph(child, style, index === 0 ? mark : undefined) : child,
    );
};
