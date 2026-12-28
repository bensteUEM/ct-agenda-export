import { churchtoolsClient } from '@churchtools/churchtools-client';
import { getEventsWithAgendas, getServiceGroups, type EventWithAgenda } from './agenda';
import {
    buildExportItems,
    createAgendaDocument,
    renumberExportItems,
    type ExportItem,
    type ResponsibleNameMode,
    type PageFormat,
    type PageOrientation,
} from './word';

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
    includePostEvent: boolean;
    serviceGroupIds: number[];
    responsibleNameMode: ResponsibleNameMode;
    pageFormat: PageFormat;
    pageOrientation: PageOrientation;
    omitStandardArrangement: boolean;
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
        includePostEvent: false,
        serviceGroupIds: [],
        responsibleNameMode: 'full',
        pageFormat: 'A5',
        pageOrientation: 'portrait',
        omitStandardArrangement: true,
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

    <section class="agenda-export__intro" aria-label="Hinweise zur Anwendung">
      <p>
        Diese Erweiterung erstellt aus dem Ablauf einer ChurchTools-Veranstaltung ein Word-Dokument.
        Sie eignet sich zur Vorbereitung und zum Ausdruck von Gottesdiensten und anderen Veranstaltungen.
      </p>
      <p>
        <strong>So wird es verwendet:</strong>
        Zeitraum wählen und Veranstaltungen laden, einen Termin auswählen und gewünschte Dienstgruppen bestimmen.
        Danach die Vorschau prüfen oder einzelne Positionen anpassen und das Word-Dokument herunterladen.
      </p>
      <p>
        <strong>Hinweis:</strong> Änderungen in der Vorschau gelten ausschließlich für den Ausdruck.
        Inhaltliche Änderungen an Notizen, Verantwortlichen oder Liedangaben bitte direkt im ChurchTools-Ablauf vornehmen.
      </p>
    </section>

    <section class="agenda-export__controls" aria-label="Exportoptionen">
      <fieldset class="agenda-export__format">
        <legend>Zeitraum</legend>
        <div class="agenda-export__format-grid">
          <div class="agenda-export__field">
            <label for="fromDate">Von</label>
            <input id="fromDate" type="date" value="${preferences.from}">
          </div>
          <div class="agenda-export__field">
            <label for="toDate">Bis</label>
            <input id="toDate" type="date" value="${preferences.to}">
          </div>
        </div>
      </fieldset>
      <fieldset class="agenda-export__format">
        <legend>Außerhalb des Ablaufs</legend>
        <div class="agenda-export__option-list">
          <label class="agenda-export__checkbox">
            <input id="includeBeforeEvent" type="checkbox" ${preferences.includeBeforeEvent ? 'checked' : ''}>
            <span>Vor dem Eventstart einbeziehen</span>
          </label>
          <label class="agenda-export__checkbox">
            <input id="includePostEvent" type="checkbox" ${preferences.includePostEvent ? 'checked' : ''}>
            <span>Nach dem Eventende einbeziehen</span>
          </label>
        </div>
      </fieldset>
      <fieldset class="agenda-export__format">
        <legend>Liedausgabe</legend>
        <label class="agenda-export__checkbox">
          <input id="omitStandardArrangement" type="checkbox" ${preferences.omitStandardArrangement ? 'checked' : ''}>
          <span>Standard-Arrangement auslassen</span>
        </label>
      </fieldset>
      <fieldset class="agenda-export__format">
        <legend>Verantwortliche darstellen</legend>
        <div class="agenda-export__field">
          <label class="agenda-export__sr-only" for="responsibleNameMode">Darstellungsart</label>
          <select id="responsibleNameMode">
            <option value="full" ${preferences.responsibleNameMode === 'full' ? 'selected' : ''}>Name und Rolle</option>
            <option value="short" ${preferences.responsibleNameMode === 'short' ? 'selected' : ''}>Kurzname und Rolle</option>
            <option value="role" ${preferences.responsibleNameMode === 'role' ? 'selected' : ''}>Nur Rolle</option>
            <option value="name-only" ${preferences.responsibleNameMode === 'name-only' ? 'selected' : ''}>Nur Name</option>
            <option value="short-name-only" ${preferences.responsibleNameMode === 'short-name-only' ? 'selected' : ''}>Nur Kurzname</option>
            <option value="none" ${preferences.responsibleNameMode === 'none' ? 'selected' : ''}>Nicht anzeigen</option>
          </select>
        </div>
      </fieldset>
      <fieldset class="agenda-export__format">
        <legend>Seitenformat</legend>
        <div class="agenda-export__format-grid">
          <div class="agenda-export__field">
            <label for="pageFormat">Papierformat</label>
            <select id="pageFormat">
              <option value="A5" ${preferences.pageFormat === 'A5' ? 'selected' : ''}>A5</option>
              <option value="A4" ${preferences.pageFormat === 'A4' ? 'selected' : ''}>A4</option>
              <option value="LETTER" ${preferences.pageFormat === 'LETTER' ? 'selected' : ''}>US Letter</option>
            </select>
          </div>
          <div class="agenda-export__field">
            <label for="pageOrientation">Ausrichtung</label>
            <select id="pageOrientation">
              <option value="portrait" ${preferences.pageOrientation === 'portrait' ? 'selected' : ''}>Hochformat</option>
              <option value="landscape" ${preferences.pageOrientation === 'landscape' ? 'selected' : ''}>Querformat</option>
            </select>
          </div>
        </div>
      </fieldset>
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

    <section id="previewSection" class="agenda-export__preview" aria-label="Dokumentvorschau">
      <div class="agenda-export__preview-header">
        <h2>Vorschau und Anpassungen</h2>
        <div class="agenda-export__preview-actions">
          <button id="resetPreview" class="agenda-export__button agenda-export__button--secondary" type="button">
            Änderungen zurücksetzen
          </button>
          <button id="exportButton" class="agenda-export__button" type="button" disabled>
            Word-Dokument herunterladen
          </button>
        </div>
      </div>
      <p id="previewEmpty" class="agenda-export__muted">Veranstaltung auswählen, um die Vorschau zu laden.</p>
      <p id="errorMessage" class="agenda-export__error" role="alert"></p>
      <div id="previewItems"></div>
    </section>
  </main>
`;

const fromInput = document.querySelector<HTMLInputElement>('#fromDate')!;
const toInput = document.querySelector<HTMLInputElement>('#toDate')!;
const includeBeforeInput = document.querySelector<HTMLInputElement>('#includeBeforeEvent')!;
const includePostInput = document.querySelector<HTMLInputElement>('#includePostEvent')!;
const omitStandardArrangementInput = document.querySelector<HTMLInputElement>('#omitStandardArrangement')!;
const responsibleNameModeSelect = document.querySelector<HTMLSelectElement>('#responsibleNameMode')!;
const pageFormatSelect = document.querySelector<HTMLSelectElement>('#pageFormat')!;
const pageOrientationSelect = document.querySelector<HTMLSelectElement>('#pageOrientation')!;
const eventSelect = document.querySelector<HTMLSelectElement>('#eventSelect')!;
const serviceGroupsElement = document.querySelector<HTMLDivElement>('#serviceGroups')!;
const loadButton = document.querySelector<HTMLButtonElement>('#loadEvents')!;
const exportButton = document.querySelector<HTMLButtonElement>('#exportButton')!;
const loadStatus = document.querySelector<HTMLSpanElement>('#loadStatus')!;
const errorMessage = document.querySelector<HTMLParagraphElement>('#errorMessage')!;
const previewItemsElement = document.querySelector<HTMLDivElement>('#previewItems')!;
const previewEmptyElement = document.querySelector<HTMLParagraphElement>('#previewEmpty')!;
const resetPreviewButton = document.querySelector<HTMLButtonElement>('#resetPreview')!;

let eventsWithAgendas: EventWithAgenda[] = [];
let exportItems: ExportItem[] = [];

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
        includePostEvent: includePostInput.checked,
        serviceGroupIds,
        responsibleNameMode: responsibleNameModeSelect.value as ResponsibleNameMode,
        pageFormat: pageFormatSelect.value as PageFormat,
        pageOrientation: pageOrientationSelect.value as PageOrientation,
        omitStandardArrangement: omitStandardArrangementInput.checked,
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
            label.addEventListener('change', () => {
                persistCurrentPreferences();
                refreshPreview();
            });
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
        refreshPreview();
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

function selectedServiceGroupMap(): Map<number, string> {
    return new Map(
        Array.from(serviceGroupsElement.querySelectorAll<HTMLInputElement>('input[type="checkbox"]'))
            .filter((input) => input.checked)
            .map((input) => [
                Number(input.value),
                input.nextElementSibling?.textContent?.trim() ?? 'Dienstgruppe',
            ]),
    );
}

function refreshPreview(): void {
    if (eventSelect.value === '') {
        exportItems = [];
        previewItemsElement.innerHTML = '';
        previewEmptyElement.hidden = false;
        previewEmptyElement.textContent = 'Veranstaltung auswählen, um die Vorschau zu laden.';
        return;
    }

    const selected = eventsWithAgendas[Number(eventSelect.value)];
    if (!selected) return;

    exportItems = buildExportItems(
        selected.agenda,
        selectedServiceGroupMap(),
        {
            includeBeforeEvent: includeBeforeInput.checked,
            includePostEvent: includePostInput.checked,
            responsibleNameMode: responsibleNameModeSelect.value as ResponsibleNameMode,
            omitStandardArrangement: omitStandardArrangementInput.checked,
        },
    );
    renderPreview();
}

function renderPreview(): void {
    previewItemsElement.innerHTML = '';
    previewEmptyElement.hidden = exportItems.length > 0;

    if (exportItems.length === 0) {
        previewEmptyElement.textContent = 'Die Auswahl enthält keine Agenda-Positionen.';
        return;
    }

    exportItems.forEach((item, index) => {
        const card = document.createElement('article');
        card.className = `agenda-export__preview-item${item.isPostEvent ? ' agenda-export__preview-item--post' : ''}`;

        const toolbar = document.createElement('div');
        toolbar.className = 'agenda-export__preview-toolbar';

        const includeLabel = document.createElement('label');
        includeLabel.className = 'agenda-export__checkbox';
        const includeInput = document.createElement('input');
        includeInput.type = 'checkbox';
        includeInput.checked = item.included;
        includeInput.addEventListener('change', () => {
            item.included = includeInput.checked;
        });
        const includeText = document.createElement('span');
        includeText.textContent = item.isHeader
            ? 'Abschnitt übernehmen'
            : item.isPostEvent
              ? 'Nach-Event-Position übernehmen'
              : 'Position übernehmen';
        includeLabel.append(includeInput, includeText);

        const moveControls = document.createElement('div');
        moveControls.className = 'agenda-export__move-controls';
        const moveUp = document.createElement('button');
        moveUp.type = 'button';
        moveUp.textContent = '↑';
        moveUp.title = 'Nach oben';
        moveUp.disabled = index === 0;
        moveUp.addEventListener('click', () => {
            [exportItems[index - 1], exportItems[index]] =
                [exportItems[index], exportItems[index - 1]];
            exportItems = renumberExportItems(exportItems);
            renderPreview();
        });
        const moveDown = document.createElement('button');
        moveDown.type = 'button';
        moveDown.textContent = '↓';
        moveDown.title = 'Nach unten';
        moveDown.disabled = index === exportItems.length - 1;
        moveDown.addEventListener('click', () => {
            [exportItems[index], exportItems[index + 1]] =
                [exportItems[index + 1], exportItems[index]];
            exportItems = renumberExportItems(exportItems);
            renderPreview();
        });
        moveControls.append(moveUp, moveDown);
        toolbar.append(includeLabel, moveControls);
        card.append(toolbar);

        const titleLabel = document.createElement('label');
        titleLabel.className = 'agenda-export__preview-field';
        const titleInput = document.createElement('input');
        titleInput.setAttribute('aria-label', 'Überschrift');
        titleInput.value = item.title;
        titleInput.addEventListener('input', () => {
            item.title = titleInput.value;
        });
        titleLabel.append(titleInput);
        card.append(titleLabel);

        if (item.songDetails) {
            const songLabel = document.createElement('label');
            songLabel.className = 'agenda-export__preview-field';
            const songInput = document.createElement('input');
            songInput.setAttribute('aria-label', 'Liedinformationen');
            songInput.value = item.songDetails;
            songInput.addEventListener('input', () => {
                item.songDetails = songInput.value;
            });
            songLabel.append(songInput);
            card.append(songLabel);
        }

        if (!item.isHeader) {
            const responsibilityLabel = document.createElement('label');
            responsibilityLabel.className = 'agenda-export__preview-field';
            responsibilityLabel.textContent = '';
            const responsibilityInput = document.createElement('textarea');
            responsibilityInput.rows = 1;
            responsibilityInput.setAttribute('aria-label', 'Verantwortliche');
            responsibilityInput.value = item.responsibility;
            responsibilityInput.addEventListener('input', () => {
                item.responsibility = responsibilityInput.value;
            });
            responsibilityLabel.append(responsibilityInput);
            card.append(responsibilityLabel);

            const noteLabel = document.createElement('label');
            noteLabel.className = 'agenda-export__preview-field';
            noteLabel.textContent = '';
            const noteInput = document.createElement('textarea');
            noteInput.rows = 1;
            noteInput.setAttribute('aria-label', 'Notiz');
            noteInput.value = item.note;
            noteInput.addEventListener('input', () => {
                item.note = noteInput.value;
            });
            noteLabel.append(noteInput);
            card.append(noteLabel);
        }

        if (item.serviceNotes.length > 0) {
            const notes = document.createElement('div');
            notes.className = 'agenda-export__service-notes';
            item.serviceNotes.forEach((note, noteIndex) => {
                const noteLabel = document.createElement('label');
                noteLabel.className = 'agenda-export__preview-field';
                noteLabel.textContent = `Bemerkung für ${note.name}`;
                const noteInput = document.createElement('textarea');
                noteInput.rows = 2;
                noteInput.value = note.note;
                noteInput.addEventListener('input', () => {
                    note.note = noteInput.value;
                    item.serviceNotes[noteIndex] = note;
                });
                noteLabel.append(noteInput);
                notes.append(noteLabel);
            });
            card.append(notes);
        }

        previewItemsElement.append(card);
    });
}

async function exportSelectedAgenda(): Promise<void> {
    if (eventSelect.value === '') return;
    showError('');
    setLoading(true);
    try {
        const selected = eventsWithAgendas[Number(eventSelect.value)];
        if (!selected) throw new Error('Bitte eine Veranstaltung auswählen.');

        persistCurrentPreferences();

        const blob = await createAgendaDocument(
            selected.agenda,
            selected.event,
            renumberExportItems(exportItems),
            {
                format: pageFormatSelect.value as PageFormat,
                orientation: pageOrientationSelect.value as PageOrientation,
            },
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
    refreshPreview();
});
includeBeforeInput.addEventListener('change', persistCurrentPreferences);
includeBeforeInput.addEventListener('change', refreshPreview);
includePostInput.addEventListener('change', persistCurrentPreferences);
includePostInput.addEventListener('change', refreshPreview);
omitStandardArrangementInput.addEventListener('change', persistCurrentPreferences);
omitStandardArrangementInput.addEventListener('change', refreshPreview);
responsibleNameModeSelect.addEventListener('change', persistCurrentPreferences);
responsibleNameModeSelect.addEventListener('change', refreshPreview);
pageFormatSelect.addEventListener('change', persistCurrentPreferences);
pageOrientationSelect.addEventListener('change', persistCurrentPreferences);
fromInput.addEventListener('change', persistCurrentPreferences);
toInput.addEventListener('change', persistCurrentPreferences);
resetPreviewButton.addEventListener('click', refreshPreview);

try {
    await Promise.all([loadServiceGroups(), loadEvents()]);
} catch (error) {
    showError(error instanceof Error ? error.message : 'Die Erweiterung konnte nicht initialisiert werden.');
    setLoading(false);
}
