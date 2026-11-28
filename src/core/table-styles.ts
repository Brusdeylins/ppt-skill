/*
**  pptc -- Deterministic PowerPoint CLI for LLM Agents
**  Copyright (c) 2026 Matthias Brusdeylins
**  Licensed under MIT license <https://spdx.org/licenses/MIT>
**
**  core/table-styles: the table styles a table may name -- PowerPoint's
**  74 built-in styles (fixed GUIDs, the same in every deck; PowerPoint and
**  LibreOffice draw them without a definition in ppt/tableStyles.xml) and
**  the styles a deck defines in its ppt/tableStyles.xml -- and the
**  resolution of a style name or GUID to the `a:tableStyleId` a table
**  carries, and back.
*/

/**  PowerPoint's built-in table styles: name and GUID, in the order of
     PowerPoint's gallery. Verified against Microsoft's list ("Working
     with Table Styles in PowerPoint 2010", MSDN hh273476) and the
     predefined styles of LibreOffice (oox predefined-table-styles.cxx):
     both agree on all 74.  */
export const BUILTIN_TABLE_STYLES: readonly (readonly [ string, string ])[] = [
    [ "No Style, No Grid", "{2D5ABB26-0587-4C30-8999-92F81FD0307C}" ],
    [ "Themed Style 1 - Accent 1", "{3C2FFA5D-87B4-456A-9821-1D502468CF0F}" ],
    [ "Themed Style 1 - Accent 2", "{284E427A-3D55-4303-BF80-6455036E1DE7}" ],
    [ "Themed Style 1 - Accent 3", "{69C7853C-536D-4A76-A0AE-DD22124D55A5}" ],
    [ "Themed Style 1 - Accent 4", "{775DCB02-9BB8-47FD-8907-85C794F793BA}" ],
    [ "Themed Style 1 - Accent 5", "{35758FB7-9AC5-4552-8A53-C91805E547FA}" ],
    [ "Themed Style 1 - Accent 6", "{08FB837D-C827-4EFA-A057-4D05807E0F7C}" ],
    [ "No Style, Table Grid", "{5940675A-B579-460E-94D1-54222C63F5DA}" ],
    [ "Themed Style 2 - Accent 1", "{D113A9D2-9D6B-4929-AA2D-F23B5EE8CBE7}" ],
    [ "Themed Style 2 - Accent 2", "{18603FDC-E32A-4AB5-989C-0864C3EAD2B8}" ],
    [ "Themed Style 2 - Accent 3", "{306799F8-075E-4A3A-A7F6-7FBC6576F1A4}" ],
    [ "Themed Style 2 - Accent 4", "{E269D01E-BC32-4049-B463-5C60D7B0CCD2}" ],
    [ "Themed Style 2 - Accent 5", "{327F97BB-C833-4FB7-BDE5-3F7075034690}" ],
    [ "Themed Style 2 - Accent 6", "{638B1855-1B75-4FBE-930C-398BA8C253C6}" ],
    [ "Light Style 1", "{9D7B26C5-4107-4FEC-AEDC-1716B250A1EF}" ],
    [ "Light Style 1 - Accent 1", "{3B4B98B0-60AC-42C2-AFA5-B58CD77FA1E5}" ],
    [ "Light Style 1 - Accent 2", "{0E3FDE45-AF77-4B5C-9715-49D594BDF05E}" ],
    [ "Light Style 1 - Accent 3", "{C083E6E3-FA7D-4D7B-A595-EF9225AFEA82}" ],
    [ "Light Style 1 - Accent 4", "{D27102A9-8310-4765-A935-A1911B00CA55}" ],
    [ "Light Style 1 - Accent 5", "{5FD0F851-EC5A-4D38-B0AD-8093EC10F338}" ],
    [ "Light Style 1 - Accent 6", "{68D230F3-CF80-4859-8CE7-A43EE81993B5}" ],
    [ "Light Style 2", "{7E9639D4-E3E2-4D34-9284-5A2195B3D0D7}" ],
    [ "Light Style 2 - Accent 1", "{69012ECD-51FC-41F1-AA8D-1B2483CD663E}" ],
    [ "Light Style 2 - Accent 2", "{72833802-FEF1-4C79-8D5D-14CF1EAF98D9}" ],
    [ "Light Style 2 - Accent 3", "{F2DE63D5-997A-4646-A377-4702673A728D}" ],
    [ "Light Style 2 - Accent 4", "{17292A2E-F333-43FB-9621-5CBBE7FDCDCB}" ],
    [ "Light Style 2 - Accent 5", "{5A111915-BE36-4E01-A7E5-04B1672EAD32}" ],
    [ "Light Style 2 - Accent 6", "{912C8C85-51F0-491E-9774-3900AFEF0FD7}" ],
    [ "Light Style 3", "{616DA210-FB5B-4158-B5E0-FEB733F419BA}" ],
    [ "Light Style 3 - Accent 1", "{BC89EF96-8CEA-46FF-86C4-4CE0E7609802}" ],
    [ "Light Style 3 - Accent 2", "{5DA37D80-6434-44D0-A028-1B22A696006F}" ],
    [ "Light Style 3 - Accent 3", "{8799B23B-EC83-4686-B30A-512413B5E67A}" ],
    [ "Light Style 3 - Accent 4", "{ED083AE6-46FA-4A59-8FB0-9F97EB10719F}" ],
    [ "Light Style 3 - Accent 5", "{BDBED569-4797-4DF1-A0F4-6AAB3CD982D8}" ],
    [ "Light Style 3 - Accent 6", "{E8B1032C-EA38-4F05-BA0D-38AFFFC7BED3}" ],
    [ "Medium Style 1", "{793D81CF-94F2-401A-BA57-92F5A7B2D0C5}" ],
    [ "Medium Style 1 - Accent 1", "{B301B821-A1FF-4177-AEE7-76D212191A09}" ],
    [ "Medium Style 1 - Accent 2", "{9DCAF9ED-07DC-4A11-8D7F-57B35C25682E}" ],
    [ "Medium Style 1 - Accent 3", "{1FECB4D8-DB02-4DC6-A0A2-4F2EBAE1DC90}" ],
    [ "Medium Style 1 - Accent 4", "{1E171933-4619-4E11-9A3F-F7608DF75F80}" ],
    [ "Medium Style 1 - Accent 5", "{FABFCF23-3B69-468F-B69F-88F6DE6A72F2}" ],
    [ "Medium Style 1 - Accent 6", "{10A1B5D5-9B99-4C35-A422-299274C87663}" ],
    [ "Medium Style 2", "{073A0DAA-6AF3-43AB-8588-CEC1D06C72B9}" ],
    [ "Medium Style 2 - Accent 1", "{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}" ],
    [ "Medium Style 2 - Accent 2", "{21E4AEA4-8DFA-4A89-87EB-49C32662AFE0}" ],
    [ "Medium Style 2 - Accent 3", "{F5AB1C69-6EDB-4FF4-983F-18BD219EF322}" ],
    [ "Medium Style 2 - Accent 4", "{00A15C55-8517-42AA-B614-E9B94910E393}" ],
    [ "Medium Style 2 - Accent 5", "{7DF18680-E054-41AD-8BC1-D1AEF772440D}" ],
    [ "Medium Style 2 - Accent 6", "{93296810-A885-4BE3-A3E7-6D5BEEA58F35}" ],
    [ "Medium Style 3", "{8EC20E35-A176-4012-BC5E-935CFFF8708E}" ],
    [ "Medium Style 3 - Accent 1", "{6E25E649-3F16-4E02-A733-19D2CDBF48F0}" ],
    [ "Medium Style 3 - Accent 2", "{85BE263C-DBD7-4A20-BB59-AAB30ACAA65A}" ],
    [ "Medium Style 3 - Accent 3", "{EB344D84-9AFB-497E-A393-DC336BA19D2E}" ],
    [ "Medium Style 3 - Accent 4", "{EB9631B5-78F2-41C9-869B-9F39066F8104}" ],
    [ "Medium Style 3 - Accent 5", "{74C1A8A3-306A-4EB7-A6B1-4F7E0EB9C5D6}" ],
    [ "Medium Style 3 - Accent 6", "{2A488322-F2BA-4B5B-9748-0D474271808F}" ],
    [ "Medium Style 4", "{D7AC3CCA-C797-4891-BE02-D94E43425B78}" ],
    [ "Medium Style 4 - Accent 1", "{69CF1AB2-1976-4502-BF36-3FF5EA218861}" ],
    [ "Medium Style 4 - Accent 2", "{8A107856-5554-42FB-B03E-39F5DBC370BA}" ],
    [ "Medium Style 4 - Accent 3", "{0505E3EF-67EA-436B-97B2-0124C06EBD24}" ],
    [ "Medium Style 4 - Accent 4", "{C4B1156A-380E-4F78-BDF5-A606A8083BF9}" ],
    [ "Medium Style 4 - Accent 5", "{22838BEF-8BB2-4498-84A7-C5851F593DF1}" ],
    [ "Medium Style 4 - Accent 6", "{16D9F66E-5EB9-4882-86FB-DCBF35E3C3E4}" ],
    [ "Dark Style 1", "{E8034E78-7F5D-4C2E-B375-FC64B27BC917}" ],
    [ "Dark Style 1 - Accent 1", "{125E5076-3810-47DD-B79F-674D7AD40C01}" ],
    [ "Dark Style 1 - Accent 2", "{37CE84F3-28C3-443E-9E96-99CF82512B78}" ],
    [ "Dark Style 1 - Accent 3", "{D03447BB-5D67-496B-8E87-E561075AD55C}" ],
    [ "Dark Style 1 - Accent 4", "{E929F9F4-4A8F-4326-A1B4-22849713DDAB}" ],
    [ "Dark Style 1 - Accent 5", "{8FD4443E-F989-4FC4-A0C8-D5A2AF1F390B}" ],
    [ "Dark Style 1 - Accent 6", "{AF606853-7671-496A-8E4F-DF71F8EC918B}" ],
    [ "Dark Style 2", "{5202B0CA-FC54-4496-8BCA-5EF66A818D29}" ],
    [ "Dark Style 2 - Accent 1/Accent 2", "{0660B408-B3CF-4A94-85FC-2B1E0A45F4A2}" ],
    [ "Dark Style 2 - Accent 3/Accent 4", "{91EBBBCC-DAD2-459C-BE2E-F6DE35CF9A28}" ],
    [ "Dark Style 2 - Accent 5/Accent 6", "{46F890A9-2807-4EBB-B81D-B2AA78EC7F39}" ]
]

/**  a table style a deck defines (ppt/tableStyles.xml)  */
export interface DeckTableStyle {
    /**  the style's GUID (`styleId`)  */
    id: string
    /**  the style's name (`styleName`)  */
    name: string
}

/**  the syntax of a table style GUID  */
const GUID = /^\{[0-9A-Fa-f]{8}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{4}-[0-9A-Fa-f]{12}\}$/

/**  other names of built-in styles (Word's name of the plain grid)  */
const ALIASES: Record<string, string> = {
    "table grid": "No Style, Table Grid"
}

/**  a style name as compared: case and runs of white space do not count  */
const nameKey = (name: string): string => name.trim().replace(/\s+/g, " ").toLowerCase()

/**  built-in GUID by name key  */
const BUILTIN_BY_NAME = new Map(BUILTIN_TABLE_STYLES.map(([ name, id ]) => [ nameKey(name), id ]))

/**  built-in name by upper-case GUID  */
const BUILTIN_BY_ID = new Map(BUILTIN_TABLE_STYLES.map(([ name, id ]) => [ id, name ]))

/**
 *  Resolve a table style -- a name or a GUID of a built-in style or of a
 *  style the deck defines -- to the GUID a table refers to.
 *
 *  @param style - the style as given (name or `{GUID}`, any case)
 *  @param deck - the styles the deck defines
 *  @returns the GUID (upper case), null when the style is unknown
 */
export const resolveTableStyle = (style: string, deck: DeckTableStyle[]): string | null => {
    if (GUID.test(style.trim())) {
        const id = style.trim().toUpperCase()
        return BUILTIN_BY_ID.has(id) || deck.some((s) => s.id.toUpperCase() === id) ? id : null
    }
    const key = nameKey(style)
    const own = deck.find((s) => nameKey(s.name) === key)
    if (own !== undefined)
        return own.id.toUpperCase()
    return BUILTIN_BY_NAME.get(key) ?? BUILTIN_BY_NAME.get(nameKey(ALIASES[key] ?? "")) ?? null
}

/**
 *  The name of a table style a table refers to: the deck's name for it,
 *  else the built-in name, else the GUID itself.
 *
 *  @param id - the GUID of `a:tableStyleId`
 *  @param deck - the styles the deck defines
 *  @returns the name, or the GUID of an unknown style
 */
export const tableStyleName = (id: string, deck: DeckTableStyle[]): string => {
    const upper = id.trim().toUpperCase()
    return deck.find((s) => s.id.toUpperCase() === upper)?.name ?? BUILTIN_BY_ID.get(upper) ?? id
}

/**
 *  The message of an unknown table style (E_SCHEMA).
 *
 *  @param style - the style as given
 *  @param deck - the styles the deck defines
 *  @returns the message, naming the deck's styles and the built-in families
 */
export const unknownTableStyle = (style: string, deck: DeckTableStyle[]): string =>
    `unknown table style '${style}' -- give a built-in PowerPoint style by name (Light Style 1-3, Medium Style 1-4, `
    + "Dark Style 1, each plain or '- Accent 1' to '- Accent 6'; Themed Style 1-2 - Accent 1-6; Dark Style 2, "
    + "'Dark Style 2 - Accent 1/Accent 2' (3/4, 5/6); 'No Style, No Grid', 'No Style, Table Grid') or GUID"
    + (deck.length > 0 ? `, or a style of the deck (${deck.map((s) => `'${s.name}'`).join(", ")})` : "")
