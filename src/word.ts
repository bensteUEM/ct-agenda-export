import {
    Document,
    HeadingLevel,
    Packer,
    Paragraph,
    TextRun,
} from 'docx';
import type { Agenda, AgendaItem, Event } from './utils/ct-types';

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

function getResponsibilities(item: AgendaItem): string {
    const responsibilities: string[] = [];

    for (const responsible of item.responsible.persons ?? []) {
        if (!responsible.person) {
            responsibilities.push(`? ${responsible.service}`);
            continue;
        }

        const title = responsible.person.title ?? 'Unbekannte Person';
        responsibilities.push(
            `${title}${responsible.accepted ? '' : ' (Angefragt)'} ${responsible.service}`,
        );
    }

    if (
        responsibilities.length === 0 &&
        item.responsible.text &&
        item.responsible.text.trim()
    ) {
        responsibilities.push(
            `${item.responsible.text} (Person statt Rolle in ChurchTools hinterlegt!)`,
        );
    }

    return responsibilities.join(', ');
}

export async function createAgendaDocument(
    agenda: Agenda,
    event: Event,
    serviceGroupNames: Map<number, string>,
    includeBeforeEvent: boolean,
): Promise<Blob> {
    const children: Paragraph[] = [
        new Paragraph({
            text: `${agenda.name}${agenda.isFinal ? '' : ' - Entwurf'}`,
            heading: HeadingLevel.TITLE,
        }),
        new Paragraph({
            children: [
                new TextRun({
                    text: `Abzug aus CT mit Änderungen bis inkl.: ${formatModifiedDate(agenda.meta?.modifiedDate)}`,
                }),
            ],
        }),
    ];

    let agendaPosition = 0;
    let reachedEventStart = false;

    for (const item of agenda.items) {
        if (!includeBeforeEvent && item.isBeforeEvent) continue;

        if (item.type === 'header') {
            children.push(
                new Paragraph({
                    text: item.title,
                    heading: HeadingLevel.HEADING_1,
                }),
            );
            continue;
        }

        if (!reachedEventStart && !item.isBeforeEvent) {
            reachedEventStart = true;
            children.push(
                new Paragraph({
                    text: 'Eventstart',
                    heading: HeadingLevel.HEADING_1,
                }),
            );
        }

        agendaPosition += 1;
        let title = `${agendaPosition} ${item.title}`;
        const song = 'song' in item
            ? item.song as { title?: string; category?: string } | undefined
            : undefined;
        if (song) {
            title += `: ${song.title ?? ''}`;
            if (song.category) title += ` (${song.category})`;
        }

        children.push(
            new Paragraph({
                text: title,
                heading: HeadingLevel.HEADING_2,
            }),
        );

        const responsibilities = getResponsibilities(item);
        if (responsibilities) {
            children.push(new Paragraph({ text: responsibilities }));
        }

        if (item.note?.trim()) {
            children.push(new Paragraph({ text: item.note }));
        }

        for (const note of item.serviceGroupNotes ?? []) {
            if (!note.note?.trim()) continue;
            const name = serviceGroupNames.get(note.serviceGroupId);
            if (!name) continue;

            children.push(
                new Paragraph({
                    text: `Bemerkung für ${name}:`,
                    heading: HeadingLevel.HEADING_4,
                }),
                new Paragraph({ text: note.note }),
            );
        }
    }

    const document = new Document({
        title: agenda.name,
        creator: 'ChurchTools agenda export',
        subject: event.name ?? '',
        sections: [{ children }],
    });

    return Packer.toBlob(document);
}
