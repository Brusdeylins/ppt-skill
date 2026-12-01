/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  engine/comments: the review comments of a deck between OOXML and the
**  read model. Modern comments (PowerPoint 365, threaded): a comment part
**  per slide (`p188:cmLst`, related from the slide and named in its
**  extension list) whose comments and replies name their authors by
**  GUID in the deck's authors part (`p188:authorLst`, related from the
**  presentation). Classic comments (PowerPoint 2019 and earlier): a
**  comment part per slide (`p:cmLst`), authors by number in
**  `ppt/commentAuthors.xml`.
*/

import type { Document, Element } from "@xmldom/xmldom"
import type { CommentInfo, CommentReplyInfo } from "../core/model.js"
import { childrenOf, drawingText, elements } from "./xml.js"

/**  the namespace of PowerPoint's modern comments  */
export const NS_P188 = "http://schemas.microsoft.com/office/powerpoint/2018/8/main"

/**  the namespace of PowerPoint's content monikers (`pc:sldMk`)  */
export const NS_PC = "http://schemas.microsoft.com/office/powerpoint/2013/main/command"

/**  the relationship types of a slide's modern comment part and the
     deck's authors part  */
export const REL_COMMENTS = "http://schemas.microsoft.com/office/2018/10/relationships/comments"
export const REL_AUTHORS = "http://schemas.microsoft.com/office/2018/10/relationships/authors"

/**  the content types of a modern comment part and the authors part  */
export const CT_COMMENTS = "application/vnd.ms-powerpoint.comments+xml"
export const CT_AUTHORS = "application/vnd.ms-powerpoint.authors+xml"

/**  the URI of the slide extension naming its modern comment part  */
export const EXT_COMMENTS = "{6950BFC3-D8DA-4A85-94F7-54DA5524770B}"

/**  an author of the deck: name and initials  */
interface Author {
    name: string
    initials: string
}

/**
 *  The authors of a deck by id: the modern authors part's (by GUID)
 *  and the classic one's (by number).
 *
 *  @param modern - the authors part (`p188:authorLst`), null without one
 *  @param classic - `ppt/commentAuthors.xml` (`p:cmAuthorLst`), null
 *                   without one
 *  @returns the authors by id
 */
export const commentAuthors = (modern: Document | null, classic: Document | null): Map<string, Author> => {
    const out = new Map<string, Author>()
    for (const a of modern === null ? [] : elements(modern, "p188:author"))
        out.set(a.getAttribute("id") ?? "", { name: a.getAttribute("name") ?? "", initials: a.getAttribute("initials") ?? "" })
    for (const a of classic === null ? [] : elements(classic, "p:cmAuthor"))
        out.set(`#${a.getAttribute("id") ?? ""}`, { name: a.getAttribute("name") ?? "", initials: a.getAttribute("initials") ?? "" })
    return out
}

/**  a comment's or reply's author, text and time in the read model  */
const entryOf = (authors: Map<string, Author>, key: string, text: string, created: string | null): CommentReplyInfo => {
    const author = authors.get(key)
    return {
        author: author?.name ?? "",
        ...(author !== undefined && author.initials !== "" && { initials: author.initials }),
        text,
        ...(created !== null && created !== "" && { created })
    }
}

/**
 *  The comments of a comment part in the read model: a modern part's
 *  comments with their replies and status, a classic part's comments.
 *
 *  @param doc - the comment part
 *  @param authors - the deck's authors (`commentAuthors`)
 *  @returns the comments in their order
 */
export const readComments = (doc: Document, authors: Map<string, Author>): CommentInfo[] => {
    const root = doc.documentElement
    if (root === null)
        return []
    if (root.localName === "cmLst" && root.namespaceURI === NS_P188)
        return childrenOf(root, [ "p188:cm" ]).map((cm): CommentInfo => {
            const body = (el: Element): string => {
                const txBody = childrenOf(el, [ "p188:txBody" ])[0]
                return txBody === undefined ? "" : drawingText(txBody)
            }
            const replies = childrenOf(childrenOf(cm, [ "p188:replyLst" ])[0] ?? null, [ "p188:reply" ])
                .map((r) => entryOf(authors, r.getAttribute("authorId") ?? "", body(r), r.getAttribute("created")))
            return {
                ...entryOf(authors, cm.getAttribute("authorId") ?? "", body(cm), cm.getAttribute("created")),
                ...([ "resolved", "closed" ].includes(cm.getAttribute("status") ?? "") && { resolved: true as const }),
                ...(replies.length > 0 && { replies })
            }
        })
    return elements(doc, "p:cm").map((cm): CommentInfo => ({
        ...entryOf(authors, `#${cm.getAttribute("authorId") ?? ""}`, elements(cm, "p:text")[0]?.textContent ?? "", cm.getAttribute("dt")),
        legacy: true
    }))
}
