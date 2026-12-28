import { churchtoolsClient } from '@churchtools/churchtools-client';
import type { Agenda, Event, ServiceGroup } from './utils/ct-types';

export interface EventWithAgenda {
    event: Event;
    agenda: Agenda;
}

export async function getEvents(from: string, to: string): Promise<Event[]> {
    return churchtoolsClient.get<Event[]>('/events', { from, to });
}

export async function getAgenda(eventId: number): Promise<Agenda | null> {
    try {
        return await churchtoolsClient.get<Agenda>(`/events/${eventId}/agenda`);
    } catch (error) {
        if (typeof error === 'object' && error !== null && 'status' in error) {
            const status = (error as { status?: number }).status;
            if (status === 404) return null;
        }
        throw error;
    }
}

export async function getEventsWithAgendas(
    from: string,
    to: string,
): Promise<EventWithAgenda[]> {
    const events = await getEvents(from, to);
    const agendaResults = await Promise.all(
        events
            .filter((event) => event.id != null && !event.isCanceled)
            .map(async (event) => {
                const agenda = await getAgenda(event.id!);
                return agenda ? { event, agenda } : null;
            }),
    );

    return agendaResults
        .filter((item): item is EventWithAgenda => item !== null)
        .sort((a, b) => {
            const aTime = a.event.startDate ? new Date(a.event.startDate).getTime() : 0;
            const bTime = b.event.startDate ? new Date(b.event.startDate).getTime() : 0;
            return aTime - bTime;
        });
}

export async function getServiceGroups(): Promise<ServiceGroup[]> {
    return churchtoolsClient.get<ServiceGroup[]>('/servicegroups');
}
