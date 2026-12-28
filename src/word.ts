import {
    Document,
    Footer,
    Header,
    HeadingLevel,
    Packer,
    Paragraph,
    PageNumber,
    PageOrientation,
    TextRun,
} from 'docx';
import type { Agenda, AgendaItem, Event } from './utils/ct-types';

export type ResponsibleNameMode = 'full' | 'short' | 'role' | 'name-only' | 'short-name-only' | 'none';

export interface ExportServiceNote {
    name: string;
    note: string;
}

export interface ExportItem {
    id: number;
    title: string;
    songDetails: string;
    responsibility: string;
    note: string;
    isHeader: boolean;
    isSong: boolean;
    isBeforeEvent: boolean;
    isPostEvent: boolean;
    included: boolean;
    position: number;
    serviceNotes: ExportServiceNote[];
}

export interface ExportOptions {
    includeBeforeEvent: boolean;
    includePostEvent: boolean;
    responsibleNameMode: ResponsibleNameMode;
    omitStandardArrangement: boolean;
}

export type PageFormat = 'A4' | 'A5' | 'LETTER';
export type PageOrientation = 'portrait' | 'landscape';

export interface PageSettings {
    format: PageFormat;
    orientation: PageOrientation;
}

function millimetersToTwip(millimeters: number): number {
    return Math.round(millimeters * 72 * 20 / 25.4);
}

function getPageSize(pageSettings: PageSettings): {
    width: number;
    height: number;
    orientation: typeof PageOrientation.PORTRAIT | typeof PageOrientation.LANDSCAPE;
} {
    const sizes: Record<PageFormat, { width: number; height: number }> = {
        A4: { width: 210, height: 297 },
        A5: { width: 148, height: 210 },
        LETTER: { width: 215.9, height: 279.4 },
    };
    const size = sizes[pageSettings.format];
    const portrait = pageSettings.orientation === 'portrait';

    return portrait
        ? {
            width: millimetersToTwip(size.width),
            height: millimetersToTwip(size.height),
            orientation: PageOrientation.PORTRAIT,
        }
        : {
            width: millimetersToTwip(size.height),
            height: millimetersToTwip(size.width),
            orientation: PageOrientation.LANDSCAPE,
        };
}

function formatModifiedDate(value: string | undefined): string {
    if (!value) return '';
    const date = new Date(value);
    if (Number.isNaN(date.getTime())) return value;
    return new Intl.DateTimeFormat('de-DE', {
        weekday: 'short',
        day: '2-digit',
        month: '2-digit',
        hour: '2-digit',
        minute: '2-digit',
        second: '2-digit',
        timeZone: 'Europe/Berlin',
    }).format(date);
}

function getResponsibilities(
    item: AgendaItem,
    responsibleNameMode: ResponsibleNameMode,
): string {
    const responsibilities: string[] = [];
    const responsible = item.responsible;

    if (!responsible) return '';
    if (responsibleNameMode === 'none') return '';

    for (const responsiblePerson of responsible.persons ?? []) {
        if (!responsiblePerson.person) {
            responsibilities.push(responsibleNameMode === 'role'
                ? responsiblePerson.service
                : `? ${responsiblePerson.service}`);
            continue;
        }

        const fullName = responsiblePerson.person.title?.trim() ?? 'Unbekannte Person';
        let name = fullName;
        if (responsibleNameMode === 'short' || responsibleNameMode === 'short-name-only') {
            const nameParts = fullName.split(/\s+/).filter(Boolean);
            if (nameParts.length > 1) {
                name = `${nameParts[0][0]}. ${nameParts[nameParts.length - 1]}`;
            }
        } else if (responsibleNameMode === 'role') {
            name = '';
        }
        let responsibility: string;
        if (responsibleNameMode === 'role') {
            responsibility = responsiblePerson.service;
        } else if (responsibleNameMode === 'name-only') {
            responsibility = `${name}${responsiblePerson.accepted ? '' : ' (Angefragt)'}`;
        } else if (responsibleNameMode === 'short-name-only') {
            responsibility = `${name}${responsiblePerson.accepted ? '' : ' (Angefragt)'}`;
        } else {
            responsibility = `${name}${responsiblePerson.accepted ? '' : ' (Angefragt)'} ${responsiblePerson.service}`;
        }
        responsibilities.push(
            responsibility.trim(),
        );
    }

    if (
        responsibilities.length === 0 &&
        responsible.text &&
        responsible.text.trim()
    ) {
        responsibilities.push(
            `${responsible.text} (Person statt Rolle in ChurchTools hinterlegt!)`,
        );
    }

    return responsibilities.join(', ');
}

function htmlToText(value: string): string {
    if (!value) return '';
    const document = new DOMParser().parseFromString(value, 'text/html');
    return (document.body.textContent ?? '').replace(/\u00a0/g, ' ').trim();
}

function richTextParagraphs(value: string): Paragraph[] {
    const plain = htmlToText(value);
    if (!value?.includes('<') || !plain) {
        return plain ? [new Paragraph({ text: plain })] : [];
    }

    const document = new DOMParser().parseFromString(value, 'text/html');

    function inlineChildren(node: Node, inheritedBold = false, inheritedItalic = false): TextRun[] {
        const runs: TextRun[] = [];

        node.childNodes.forEach((child) => {
            if (child.nodeType === Node.TEXT_NODE) {
                const text = child.textContent?.replace(/\u00a0/g, ' ');
                if (text) runs.push(new TextRun({ text, bold: inheritedBold, italics: inheritedItalic }));
                return;
            }
            if (!(child instanceof HTMLElement)) return;

            if (child.tagName === 'BR') {
                runs.push(new TextRun({ text: '', break: 1 }));
                return;
            }

            const isBold = inheritedBold || ['B', 'STRONG'].includes(child.tagName);
            const isItalic = inheritedItalic || ['I', 'EM'].includes(child.tagName);
            runs.push(...inlineChildren(child, isBold, isItalic));
        });

        return runs;
    }

    const paragraphs: Paragraph[] = [];
    const blocks = Array.from(document.body.children);
    if (blocks.length === 0) {
        const runs = inlineChildren(document.body);
        if (runs.length) paragraphs.push(new Paragraph({ children: runs }));
        return paragraphs;
    }

    blocks.forEach((block) => {
        if (block.tagName === 'UL' || block.tagName === 'OL') {
            Array.from(block.children).forEach((item) => {
                const runs = inlineChildren(item);
                if (runs.length) {
                    paragraphs.push(new Paragraph({
                        children: runs,
                        bullet: { level: 0 },
                    }));
                }
            });
            return;
        }

        const runs = inlineChildren(block);
        if (runs.length) paragraphs.push(new Paragraph({ children: runs }));
    });

    return paragraphs;
}

export function formatEventDate(value: string | undefined): string {
    if (!value) return 'Unbekannter Termin';
    return new Intl.DateTimeFormat('de-DE', {
        weekday: 'short',
        day: '2-digit',
        month: '2-digit',
        year: 'numeric',
        hour: '2-digit',
        minute: '2-digit',
        timeZone: 'Europe/Berlin',
    }).format(new Date(value));
}

export function formatEventHeader(value: string | undefined): string {
    if (!value) return 'Unbekannter Termin';
    return new Intl.DateTimeFormat('de-DE', {
        weekday: 'long',
        day: '2-digit',
        month: '2-digit',
        year: 'numeric',
        hour: '2-digit',
        minute: '2-digit',
        timeZone: 'Europe/Berlin',
    }).format(new Date(value));
}

function formatSongItem(
    itemTitle: string,
    songTitle: string | undefined,
    category: string | undefined,
    key: string | undefined,
    arrangement: string | undefined,
    omitStandardArrangement: boolean,
    position: number,
): { heading: string; details: string } {
    const cleanItemTitle = itemTitle.trim();
    const cleanSongTitle = songTitle?.trim() ?? '';
    const colonIndex = cleanItemTitle.indexOf(':');

    let heading: string;
    let reference: string;

    if (colonIndex >= 0) {
        heading = cleanItemTitle.slice(0, colonIndex).trim();
        reference = cleanItemTitle.slice(colonIndex + 1).trim();

        if (!reference && cleanSongTitle) {
            reference = cleanSongTitle;
        } else if (cleanSongTitle && cleanSongTitle !== reference) {
            if (!reference.startsWith(cleanSongTitle)) {
                reference = cleanSongTitle;
            }
        }
    } else {
        heading = cleanItemTitle;
        const hasSongNumber = /^\d+\s+/.test(cleanItemTitle);
        reference = hasSongNumber ? '' : cleanSongTitle;
    }

    heading = position > 0 ? `${position} ${heading}` : heading;

    const details = [
        category?.trim(),
        reference || (!cleanItemTitle.match(/^\d+\s+/) ? cleanSongTitle : ''),
        key?.trim() ? `Tonart ${key.trim()}` : '',
        arrangement?.trim()
            && !(omitStandardArrangement
                && /^standard(?:-|\s)?arrangement$/i.test(arrangement.trim()))
            ? `Arrangement ${arrangement.trim()}`
            : '',
    ].filter((value): value is string => Boolean(value));

    return {
        heading,
        details: Array.from(new Set(details)).join(' — '),
    };
}

export function buildExportItems(
    agenda: Agenda,
    serviceGroupNames: Map<number, string>,
    options: ExportOptions,
): ExportItem[] {
    const items: ExportItem[] = [];
    let position = 0;
    let postEvent = false;

    for (const item of agenda.items) {
        const isHeader = item.type === 'header';
        const normalizedTitle = item.title.trim().toLowerCase();
        if (normalizedTitle === 'eventende') postEvent = true;

        const isPostEvent = postEvent;
        if (!options.includeBeforeEvent && item.isBeforeEvent) continue;
        if (isPostEvent && !options.includePostEvent) {
            continue;
        }

        let title = item.title;
        const originalTitle = item.title;
        let songDetails = '';
        if (!isHeader) {
            position += 1;
            title = `${position} ${item.title}`;
        }

        const song = (item as AgendaItem & {
            song?: {
                title?: string;
                category?: string;
                key?: string;
                arrangement?: string;
            };
        }).song;
        if (song) {
            const formattedSong = formatSongItem(
                originalTitle,
                song.title,
                song.category,
                song.key,
                song.arrangement,
                options.omitStandardArrangement,
                isHeader ? 0 : position,
            );
            title = formattedSong.heading;
            songDetails = formattedSong.details;
        }

        const serviceNotes: ExportServiceNote[] = (item.serviceGroupNotes ?? [])
            .filter((note) => note.note?.trim() && serviceGroupNames.has(note.serviceGroupId))
            .map((note) => ({
                name: serviceGroupNames.get(note.serviceGroupId)!,
                note: note.note,
            }));

        items.push({
            id: item.id,
            title,
            songDetails,
            responsibility: getResponsibilities(item, options.responsibleNameMode),
            note: item.note?.trim() ?? '',
            isHeader,
            isSong: Boolean(song),
            isBeforeEvent: item.isBeforeEvent,
            isPostEvent,
            included: true,
            position: isHeader ? 0 : position,
            serviceNotes,
        });
    }

    return items;
}

export function renumberExportItems(items: ExportItem[]): ExportItem[] {
    let position = 0;
    return items.map((item) => {
        if (item.isHeader) return item;
        position += 1;
        const baseTitle = item.title.replace(/^\d+\s+/, '');
        return {
            ...item,
            position,
            title: `${position} ${baseTitle}`,
            songDetails: item.songDetails,
        };
    });
}

export async function createAgendaDocument(
    agenda: Agenda,
    event: Event,
    items: ExportItem[],
    pageSettings: PageSettings = { format: 'A5', orientation: 'portrait' },
): Promise<Blob> {
    const eventTitle = event.name?.trim() || agenda.name;
    const eventHeaderDate = formatEventHeader(event.startDate);
    const children: Paragraph[] = [
        new Paragraph({
            text: `${eventTitle}${agenda.isFinal ? '' : ' - Entwurf'}`,
            heading: HeadingLevel.TITLE,
        }),
    ];

    let agendaPosition = 0;
    for (const item of items) {
        if (!item.included) continue;

        if (item.isHeader) {
            children.push(
                new Paragraph({
                    text: item.title,
                    heading: HeadingLevel.HEADING_1,
                }),
            );
            continue;
        }

        agendaPosition += 1;
        const title = item.title.replace(/^\d+\s+/, '');

        children.push(
            new Paragraph({
                text: `${agendaPosition} ${title}`,
                heading: HeadingLevel.HEADING_2,
            }),
        );

        if (item.songDetails) {
            children.push(new Paragraph({
                children: [
                    new TextRun({
                        text: item.songDetails,
                        italics: true,
                        color: '666666',
                    }),
                ],
            }));
        }

        if (item.responsibility) {
            children.push(new Paragraph({
                children: [
                    new TextRun({ text: item.responsibility, italics: true }),
                ],
            }));
        }

        children.push(...richTextParagraphs(item.note));

        for (const note of item.serviceNotes) {
            children.push(
                new Paragraph({
                    text: `Bemerkung für ${note.name}:`,
                    heading: HeadingLevel.HEADING_4,
                }),
                ...richTextParagraphs(note.note),
            );
        }
    }

    const pageSize = getPageSize(pageSettings);
    const document = new Document({
        title: eventTitle,
        creator: 'ChurchTools agenda export',
        subject: event.name ?? '',
        sections: [{
            properties: {
                page: {
                    size: {
                        width: pageSize.width,
                        height: pageSize.height,
                        orientation: pageSize.orientation,
                    },
                    margin: {
                        top: millimetersToTwip(12),
                        right: millimetersToTwip(12),
                        bottom: millimetersToTwip(12),
                        left: millimetersToTwip(12),
                        header: millimetersToTwip(6),
                        footer: millimetersToTwip(6),
                    },
                },
            },
            headers: {
                default: new Header({
                children: [new Paragraph({
                    children: [
                        new TextRun({ text: `${eventTitle} — ${eventHeaderDate}`, bold: true }),
                    ],
                })],
                }),
            },
            footers: {
                default: new Footer({
                children: [new Paragraph({
                    children: [
                        new TextRun({
                            text: `Abzug aus CT mit Änderungen bis inkl.: ${formatModifiedDate(agenda.meta?.modifiedDate)}  |  Seite `,
                            size: 16,
                            color: '666666',
                        }),
                        new TextRun({
                            children: [PageNumber.CURRENT],
                            size: 16,
                            color: '666666',
                        }),
                    ],
                })],
                }),
            },
            children,
        }],
    });

    return Packer.toBlob(document);
}
