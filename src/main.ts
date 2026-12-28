import { churchtoolsClient } from '@churchtools/churchtools-client';
import { getEventsWithAgendas, getServiceGroups, type EventWithAgenda } from './agenda';
import { createAgendaDocument } from './word';

if (import.meta.env.MODE === 'development') {
    import('./utils/reset.css');
    import('./styles.css');
} else {
    import('./styles.css');
}

declare const window: Window &
    typeof globalThis & {
        settings: { base_url?: string };
    };

const baseUrl = window.settings?.base_url ?? import.meta.env.VITE_BASE_URL;
churchtoolsClient.setBaseUrl(baseUrl);

const username = import.meta.env.VITE_USERNAME;
const password = import.meta.env.VITE_PASSWORD;
if (import.meta.env.MODE === 'development' && username && password) {
    await churchtoolsClient.post('/login', { username, password });
}

export const KEY = import.meta.env.VITE_KEY;

interface ExportPreferences {
    from: string;
    to: string;
    includeBeforeEvent: boolean;
    serviceGroupIds: number[];
}

const preferenceKey = `${KEY}:export-preferences`;

function localDate(offsetDays = 0): string {
    const date = new Date();
    date.setHours(12, 0, 0, 0);
    date.setDate(date.getDate() + offsetDays);
    return date.toISOString().slice(0, 10);
}

function loadPreferences(): ExportPreferences {
    const defaults: ExportPreferences = {
        from: localDate(),
        to: localDate(30),
        includeBeforeEvent: false,
        serviceGroupIds: [],
    };

    try {
        return { ...defaults, ...JSON.parse(localStorage.getItem(preferenceKey) ?? '{}') };
    } catch {
        return defaults;
    }
}

function savePreferences(preferences: ExportPreferences): void {
    localStorage.setItem(preferenceKey, JSON.stringify(preferences));
}

function escapeFilename(value: string): string {
    return value.replace(/[<>:"/\\|?*\u0000-\u001F]/g, '-').trim();
}

const app = document.querySelector<HTMLDivElement>('#app')!;
const preferences = loadPreferences();

app.innerHTML = `
  <main class="agenda-export">
    <header class="agenda-export__header">
      <div>
        <p class="agenda-export__eyebrow">ChurchTools</p>
        <h1>Ablauf exportieren</h1>
      </div>
      <span id="loadStatus" class="agenda-export__status" aria-live="polite"></span>
    </header>

    <section class="agenda-export__controls" aria-label="Exportoptionen">
      <div class="agenda-export__field">
        <label for="fromDate">Von</label>
        <input id="fromDate" type="date" value="${preferences.from}">
      </div>
      <div class="agenda-export__field">
        <label for="toDate">Bis</label>
        <input id="toDate" type="date" value="${preferences.to}">
      </div>
      <label class="agenda-export__checkbox">
        <input id="includeBeforeEvent" type="checkbox" ${preferences.includeBeforeEvent ? 'checked' : ''}>
        <span>Positionen vor dem Eventstart einbeziehen</span>
      </label>
      <button id="loadEvents" class="agenda-export__button agenda-export__button--secondary" type="button">
        Veranstaltungen laden
      </button>
    </section>

    <section class="agenda-export__workspace">
      <div class="agenda-export__panel">
        <h2>Veranstaltung</h2>
        <select id="eventSelect" size="12" aria-label="Veranstaltung auswählen">
          <option disabled>Bitte Veranstaltungen laden</option>
        </select>
      </div>

      <div class="agenda-export__panel">
        <h2>Dienstgruppen</h2>
        <div id="serviceGroups" class="agenda-export__groups">
          <p class="agenda-export__muted">Dienstgruppen werden geladen…</p>
        </div>
      </div>
    </section>

    <footer class="agenda-export__footer">
      <p id="errorMessage" class="agenda-export__error" role="alert"></p>
      <button id="exportButton" class="agenda-export__button" type="button" disabled>
        Word-Dokument herunterladen
      </button>
    </footer>
  </main>
`;

const fromInput = document.querySelector<HTMLInputElement>('#fromDate')!;
const toInput = document.querySelector<HTMLInputElement>('#toDate')!;
const includeBeforeInput = document.querySelector<HTMLInputElement>('#includeBeforeEvent')!;
const eventSelect = document.querySelector<HTMLSelectElement>('#eventSelect')!;
const serviceGroupsElement = document.querySelector<HTMLDivElement>('#serviceGroups')!;
const loadButton = document.querySelector<HTMLButtonElement>('#loadEvents')!;
const exportButton = document.querySelector<HTMLButtonElement>('#exportButton')!;
const loadStatus = document.querySelector<HTMLSpanElement>('#loadStatus')!;
const errorMessage = document.querySelector<HTMLParagraphElement>('#errorMessage')!;

let eventsWithAgendas: EventWithAgenda[] = [];

function setLoading(loading: boolean): void {
    loadButton.disabled = loading;
    exportButton.disabled = loading || eventSelect.value === '';
    loadStatus.textContent = loading ? 'Laden…' : '';
}

function showError(message: string): void {
    errorMessage.textContent = message;
}

function persistCurrentPreferences(): void {
    const serviceGroupIds = Array.from(
        serviceGroupsElement.querySelectorAll<HTMLInputElement>('input[type="checkbox"]:checked'),
        (input) => Number(input.value),
    );
    savePreferences({
        from: fromInput.value,
        to: toInput.value,
        includeBeforeEvent: includeBeforeInput.checked,
        serviceGroupIds,
    });
}

async function loadServiceGroups(): Promise<void> {
    const groups = await getServiceGroups();
    const savedIds = new Set(preferences.serviceGroupIds);

    serviceGroupsElement.innerHTML = '';
    groups
        .filter((group) => group.id != null)
        .sort((a, b) => (a.sortKey ?? 0) - (b.sortKey ?? 0))
        .forEach((group) => {
            const label = document.createElement('label');
            label.className = 'agenda-export__group';

            const input = document.createElement('input');
            input.type = 'checkbox';
            input.value = String(group.id);
            input.checked = savedIds.size === 0
                ? group.name === 'Programm'
                : savedIds.has(group.id!);

            const span = document.createElement('span');
            span.textContent = group.name ?? `Dienstgruppe ${group.id}`;
            label.append(input, span);
            label.addEventListener('change', persistCurrentPreferences);
            serviceGroupsElement.append(label);
        });
}

async function loadEvents(): Promise<void> {
    showError('');
    if (!fromInput.value || !toInput.value) {
        showError('Bitte einen gültigen Zeitraum wählen.');
        return;
    }
    if (fromInput.value > toInput.value) {
        showError('Das Startdatum darf nicht nach dem Enddatum liegen.');
        return;
    }

    setLoading(true);
    try {
        eventsWithAgendas = await getEventsWithAgendas(fromInput.value, toInput.value);
        eventSelect.innerHTML = '';

        if (eventsWithAgendas.length === 0) {
            const option = document.createElement('option');
            option.disabled = true;
            option.textContent = 'Keine Veranstaltungen mit Ablauf gefunden';
            eventSelect.append(option);
        } else {
            eventsWithAgendas.forEach(({ event }, index) => {
                const option = document.createElement('option');
                option.value = String(index);
                option.textContent = `${formatEventDate(event.startDate)}  |  ${event.name ?? 'Ohne Titel'}`;
                eventSelect.append(option);
            });
            eventSelect.selectedIndex = 0;
        }
        persistCurrentPreferences();
        setLoading(false);
    } catch (error) {
        setLoading(false);
        showError(error instanceof Error ? error.message : 'Veranstaltungen konnten nicht geladen werden.');
    }
}

function formatEventDate(value: string | undefined): string {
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

async function exportSelectedAgenda(): Promise<void> {
    if (eventSelect.value === '') return;
    showError('');
    setLoading(true);
    try {
        const selected = eventsWithAgendas[Number(eventSelect.value)];
        if (!selected) throw new Error('Bitte eine Veranstaltung auswählen.');

        const selectedServiceGroupIds = Array.from(
            serviceGroupsElement.querySelectorAll<HTMLInputElement>('input[type="checkbox"]:checked'),
            (input) => Number(input.value),
        );
        persistCurrentPreferences();

        const blob = await createAgendaDocument(
            selected.agenda,
            selected.event,
            new Map(
                Array.from(serviceGroupsElement.querySelectorAll<HTMLInputElement>('input[type="checkbox"]'))
                    .filter((input) => selectedServiceGroupIds.includes(Number(input.value)))
                    .map((input) => [Number(input.value), input.nextElementSibling?.textContent ?? 'Dienstgruppe']),
            ),
            includeBeforeInput.checked,
        );

        const url = URL.createObjectURL(blob);
        const anchor = document.createElement('a');
        anchor.href = url;
        anchor.download = `${escapeFilename(selected.agenda.name || selected.event.name || 'Ablauf')}.docx`;
        document.body.append(anchor);
        anchor.click();
        anchor.remove();
        URL.revokeObjectURL(url);
    } catch (error) {
        showError(error instanceof Error ? error.message : 'Das Dokument konnte nicht erstellt werden.');
    } finally {
        setLoading(false);
    }
}

loadButton.addEventListener('click', loadEvents);
exportButton.addEventListener('click', exportSelectedAgenda);
eventSelect.addEventListener('change', () => {
    exportButton.disabled = eventSelect.value === '';
});
includeBeforeInput.addEventListener('change', persistCurrentPreferences);
fromInput.addEventListener('change', persistCurrentPreferences);
toInput.addEventListener('change', persistCurrentPreferences);

try {
    await Promise.all([loadServiceGroups(), loadEvents()]);
} catch (error) {
    showError(error instanceof Error ? error.message : 'Die Erweiterung konnte nicht initialisiert werden.');
    setLoading(false);
}
