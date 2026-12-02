import * as React from 'react';
import { MessageBar, MessageBarType, Spinner } from '@fluentui/react';
import { ISPHttpClientOptions, SPHttpClient } from '@microsoft/sp-http';

import styles from './ModernEvents.module.scss';
import { DateRange, ICustomEventsCalendarEvent, IFollowedSiteItem, WebPartMode } from '../../Shared/Service/types';
import { MSGraphService } from '../../Shared/Service/MSGraphService';
import { SocialAPIFollowedSitesService } from '../../Shared/Service/SocialAPIFollowedSitesService';
import { IEventsProps } from './IModernEventsProps';

interface ISearchCell {
  Key: string;
  Value: string;
}

interface ISearchRow {
  Cells?: ISearchCell[] | { results?: ISearchCell[] };
}

interface ISearchPage {
  PrimaryQueryResult?: {
    RelevantResults?: {
      TotalRows?: number;
      Table?: { Rows?: ISearchRow[] | { results?: ISearchRow[] } };
    };
  };
  d?: {
    query?: ISearchPage;
    postquery?: ISearchPage;
  };
}

interface ISharePointEventList {
  Id: string;
  Title: string;
}

interface ISharePointEventItem {
  Id: number;
  Title?: string;
  EventDate?: string;
  EndDate?: string;
  fAllDayEvent?: boolean | string;
  Category?: string;
  Description?: string;
  Location?: string;
}

interface ISharePointCollection<T> {
  value?: T[];
  '@odata.nextLink'?: string;
  'odata.nextLink'?: string;
  d?: {
    results?: T[];
    __next?: string;
  };
}

interface IDateBounds {
  from: Date;
  to?: Date;
}

interface ISubscribedEventsState {
  events: ICustomEventsCalendarEvent[];
  dataLoaded: boolean;
  isError: boolean;
  errorMessage: string;
  selectedCategory: string;
  filterFrom: Date;
  filterTo: Date | null;
}

const searchPageSize = 500;
const maxSearchRows = 10000;
const searchProperties = [
  'Title', 'Description', 'EventDateOWSDATE', 'EndDateOWSDATE', 'CategoryOWSCHCS',
  'SiteTitle', 'BannerImageUrlOWSMTXT', 'ListId', 'ListItemId', 'IsAllDayEvent',
  'Location', 'SPSiteUrl', 'TekexEventLink', 'Path'
].join(',');

class SubscribedEventsView extends React.Component<IEventsProps, ISubscribedEventsState> {
  private requestId = 0;

  public componentWillUnmount(): void {
    this.requestId++;
  }

  public constructor(props: IEventsProps) {
    super(props);
    const dateFilters = this.getPresetDateFilters(props.webpartDateRange, props.From, props.To);
    this.state = {
      events: [],
      dataLoaded: false,
      isError: false,
      errorMessage: '',
      selectedCategory: '',
      filterFrom: dateFilters.filterFrom,
      filterTo: dateFilters.filterTo
    };
  }

  public async componentDidMount(): Promise<void> {
    await this.loadEvents();
  }

  public async componentDidUpdate(previousProps: IEventsProps): Promise<void> {
    if (
      previousProps.webpartDateRange !== this.props.webpartDateRange ||
      previousProps.From !== this.props.From ||
      previousProps.To !== this.props.To
    ) {
      const dateFilters = this.getPresetDateFilters(this.props.webpartDateRange, this.props.From, this.props.To);
      this.setState(dateFilters, () => this.loadEvents());
      return;
    }
    if (
      previousProps.useGraphToggle !== this.props.useGraphToggle ||
      previousProps.webpartMode !== this.props.webpartMode
    ) {
      await this.loadEvents();
    }
  }

  private getPresetDateFilters(range: DateRange | undefined, fromValue: Date, toValue: Date): { filterFrom: Date; filterTo: Date | null } {
    const from = range === DateRange.SelectDateRange && this.isValidDate(fromValue)
      ? new Date(fromValue.getTime()) : new Date();
    from.setHours(0, 0, 0, 0);
    const to = range === DateRange.SelectDateRange && this.isValidDate(toValue)
      ? new Date(toValue.getTime()) : new Date(from.getTime());
    to.setHours(0, 0, 0, 0);

    switch (range) {
      case DateRange.AllUpcoming:
        return { filterFrom: from, filterTo: null };
      case DateRange.TwoWeeks:
        to.setDate(from.getDate() + 13);
        return { filterFrom: from, filterTo: to };
      case DateRange.Month:
        to.setMonth(from.getMonth() + 1);
        to.setDate(to.getDate() - 1);
        return { filterFrom: from, filterTo: to };
      case DateRange.Quarter:
        to.setMonth(from.getMonth() + 3);
        to.setDate(to.getDate() - 1);
        return { filterFrom: from, filterTo: to };
      case DateRange.SelectDateRange:
        return {
          filterFrom: from,
          filterTo: this.isValidDate(toValue) ? to : null
        };
      case DateRange.OneWeek:
      default:
        to.setDate(from.getDate() + (6 - from.getDay()));
        return { filterFrom: from, filterTo: to };
    }
  }

  private async loadEvents(): Promise<void> {
    const requestId = ++this.requestId;
    this.setState({ events: [], dataLoaded: false, isError: false, errorMessage: '' });
    try {
      const followedSites = this.props.useGraphToggle
        ? await MSGraphService.getFollowedSitesByGraph(this.props.context.msGraphClientFactory)
        : await SocialAPIFollowedSitesService.getFollowedSites(
          this.props.context.spHttpClient,
          this.props.context.pageContext.web.absoluteUrl
        );
      const sites = this.getUniqueSiteUrls(followedSites);
      if (requestId !== this.requestId) { return; }
      const events = await this.getSubscribedEvents(sites);
      if (requestId !== this.requestId) { return; }
      this.setState({
        events,
        dataLoaded: true,
        isError: false
      });
    } catch (error) {
      if (requestId !== this.requestId) { return; }
      this.setState({
        dataLoaded: true,
        isError: true,
        errorMessage: error instanceof Error ? error.message : String(error)
      });
    }
  }

  private getUniqueSiteUrls(followedSites: IFollowedSiteItem[]): string[] {
    const urls = followedSites
      .map((site) => (site.Uri || '').replace(/\/$/, ''))
      .filter((url) => /^https?:\/\//i.test(url));
    const uniqueUrls: string[] = [];
    urls.forEach((url) => {
      if (uniqueUrls.indexOf(url) === -1) {
        uniqueUrls.push(url);
      }
    });
    return uniqueUrls;
  }

  private getDateBounds(): IDateBounds {
    const from = new Date(this.state.filterFrom.getTime());
    from.setHours(0, 0, 0, 0);
    if (!this.state.filterTo) {
      return { from };
    }
    const to = new Date(this.state.filterTo.getTime());
    to.setDate(to.getDate() + 1);
    to.setHours(0, 0, 0, 0);
    return { from, to };
  }

  private isValidDate(value: Date | null | undefined): value is Date {
    return value instanceof Date && !isNaN(value.getTime());
  }

  private formatDateInput(value: Date | null): string {
    if (!value) {
      return '';
    }
    const month = `0${value.getMonth() + 1}`.slice(-2);
    const day = `0${value.getDate()}`.slice(-2);
    return `${value.getFullYear()}-${month}-${day}`;
  }

  private handleDateFilterChange(field: 'from' | 'to', value: string): void {
    if (!value) {
      if (field === 'to') {
        this.setState({ filterTo: null }, () => this.loadEvents());
      }
      return;
    }
    const parts = value.split('-').map((part) => parseInt(part, 10));
    const date = new Date(parts[0], parts[1] - 1, parts[2]);
    if (isNaN(date.getTime())) {
      return;
    }

    if (field === 'from') {
      const filterTo = this.state.filterTo && this.state.filterTo < date ? date : this.state.filterTo;
      this.setState({ filterFrom: date, filterTo }, () => this.loadEvents());
    } else if (date >= this.state.filterFrom) {
      this.setState({ filterTo: date }, () => this.loadEvents());
    }
  }

  private async getSubscribedEvents(siteUrls: string[]): Promise<ICustomEventsCalendarEvent[]> {
    if (!siteUrls.length) {
      return [];
    }

    const bounds = this.getDateBounds();
    const events: ICustomEventsCalendarEvent[] = [];
    let failures = 0;
    for (const siteUrl of siteUrls) {
      try {
        events.push(...await this.getEventsFromEventLists(siteUrl, bounds));
      } catch (error) {
        console.warn('Events REST request failed; trying Search', error);
        try {
          events.push(...await this.getSearchEvents(siteUrl, bounds));
        } catch (searchError) {
          failures++;
          console.warn('Events Search request failed', searchError);
        }
      }
    }
    if (failures === siteUrls.length) {
      throw new Error('Unable to retrieve events from the selected sites.');
    }
    return events.sort((a, b) => a.start.getTime() - b.start.getTime());
  }

  private async getEventsFromEventLists(siteUrl: string, bounds: IDateBounds): Promise<ICustomEventsCalendarEvent[]> {
    const events: ICustomEventsCalendarEvent[] = [];
    const listsUrl = `${siteUrl}/_api/web/lists?$select=Id,Title` +
      `&$filter=${encodeURIComponent('BaseTemplate eq 106 and Hidden eq false')}`;
    const eventLists: ISharePointEventList[] = [];
    let listsNextLink: string | undefined = listsUrl;
    while (listsNextLink) {
      const listsPage: ISharePointCollection<ISharePointEventList> =
        await this.getSharePointCollection<ISharePointEventList>(listsNextLink);
      eventLists.push(...(listsPage.value || listsPage.d?.results || []));
      listsNextLink = listsPage['@odata.nextLink'] || listsPage['odata.nextLink'] || listsPage.d?.__next;
    }

    for (let listIndex = 0; listIndex < eventLists.length; listIndex++) {
      const list = eventLists[listIndex];
      const listId = list.Id.replace(/[{}]/g, '');
      const dateFilter = `EndDate ge datetime'${bounds.from.toISOString()}'` +
        (bounds.to ? ` and EventDate lt datetime'${bounds.to.toISOString()}'` : '');
      let itemsUrl = `${siteUrl}/_api/web/lists(guid'${listId}')/items` +
        `?$select=Id,Title,EventDate,EndDate,fAllDayEvent,Category,Description,Location` +
        `&$filter=${encodeURIComponent(dateFilter)}&$orderby=EventDate asc&$top=500`;

      while (itemsUrl) {
        const itemsPage = await this.getSharePointCollection<ISharePointEventItem>(itemsUrl);
        (itemsPage.value || itemsPage.d?.results || []).forEach((item) => {
          const start = new Date(item.EventDate || '');
          if (isNaN(start.getTime())) {
            return;
          }
          const end = new Date(item.EndDate || item.EventDate || '');
          events.push({
            title: item.Title || 'Untitled event',
            description: item.Description,
            start,
            end: isNaN(end.getTime()) ? start : end,
            url: this.getEventUrl(siteUrl, listId, String(item.Id)),
            allDay: item.fAllDayEvent === true || /^(true|1)$/i.test(String(item.fAllDayEvent || '')),
            category: item.Category,
            location: item.Location,
            BannerImageUrl: undefined,
            siteName: list.Title,
            siteUrl,
            externalUrl: undefined
          });
        });
        itemsUrl = itemsPage['@odata.nextLink'] || itemsPage['odata.nextLink'] || itemsPage.d?.__next || '';
      }
    }

    return events;
  }

  private async getSharePointCollection<T>(url: string): Promise<ISharePointCollection<T>> {
    const response = await this.props.context.spHttpClient.get(url, SPHttpClient.configurations.v1);
    if (!response.ok) {
      throw new Error(`SharePoint request failed (${response.status} ${response.statusText})`);
    }
    return await response.json() as ISharePointCollection<T>;
  }

  private async getSearchEvents(siteUrl: string, bounds: IDateBounds): Promise<ICustomEventsCalendarEvent[]> {
    const events: ICustomEventsCalendarEvent[] = [];
    const dateFilter = ` AND contentclass:STS_ListItem_Events AND EndDateOWSDATE>=${bounds.from.toISOString()}` +
      (bounds.to ? ` AND EventDateOWSDATE<${bounds.to.toISOString()}` : '');
    const query = `SPSiteUrl:"${siteUrl.replace(/"/g, '\\"')}"${dateFilter}`;

    let startRow = 0;
    while (startRow < maxSearchRows) {
      const page = await this.searchEvents(query, startRow);
      const rawRows = page.PrimaryQueryResult?.RelevantResults?.Table?.Rows;
      const rows = Array.isArray(rawRows) ? rawRows : rawRows?.results || [];
      if (!rows.length) {
        break;
      }

      rows.forEach((row) => {
        const event = this.toCalendarEvent(row);
        if (event) {
          events.push(event);
        }
      });

      startRow += rows.length;
      const totalRows = page.PrimaryQueryResult?.RelevantResults?.TotalRows;
      if ((typeof totalRows === 'number' && startRow >= totalRows) || rows.length < searchPageSize) {
        break;
      }
    }

    return events;
  }

  private async searchEvents(query: string, startRow: number): Promise<ISearchPage> {
    const webUrl = this.props.context.pageContext.web.absoluteUrl;
    const requestOptions: ISPHttpClientOptions = {
      headers: {
        Accept: 'application/json;odata=nometadata',
        'Content-Type': 'application/json;odata=nometadata'
      },
      body: JSON.stringify({
        request: {
          Querytext: query,
          SelectProperties: { results: searchProperties.split(',') },
          RowLimit: searchPageSize,
          StartRow: startRow,
          TrimDuplicates: false
        }
      })
    };
    const response = await this.props.context.spHttpClient.post(
      `${webUrl}/_api/search/postquery`,
      SPHttpClient.configurations.v1,
      requestOptions
    );
    if (!response.ok) {
      throw new Error(`SharePoint Search failed (${response.status} ${response.statusText})`);
    }

    const payload = await response.json() as ISearchPage;
    return payload.d?.postquery || payload.d?.query || payload;
  }

  private toCalendarEvent(row: ISearchRow): ICustomEventsCalendarEvent | undefined {
    const properties: { [key: string]: string } = {};
    const cells = Array.isArray(row.Cells) ? row.Cells : row.Cells?.results || [];
    cells.forEach((cell) => {
      properties[cell.Key] = cell.Value;
    });

    const start = new Date(properties.EventDateOWSDATE);
    if (isNaN(start.getTime())) {
      return undefined;
    }
    const end = new Date(properties.EndDateOWSDATE || properties.EventDateOWSDATE);
    const siteUrl = properties.SPSiteUrl || '';
    const listItemId = properties.ListItemId || '';
    const listId = (properties.ListId || '').replace(/[{}]/g, '');
    const internalUrl = listItemId && listId
      ? this.getEventUrl(siteUrl, listId, listItemId)
      : properties.Path || siteUrl;

    return {
      title: properties.Title || 'Untitled event',
      description: properties.Description,
      start,
      end: isNaN(end.getTime()) ? start : end,
      url: internalUrl,
      allDay: /^(true|1)$/i.test(properties.IsAllDayEvent || ''),
      category: properties.CategoryOWSCHCS,
      location: properties.Location,
      BannerImageUrl: properties.BannerImageUrlOWSMTXT,
      siteName: properties.SiteTitle,
      siteUrl,
      externalUrl: properties.TekexEventLink
    };
  }

  private getEventUrl(siteUrl: string, listId: string, itemId: string): string {
    return `${siteUrl}/_layouts/15/Event.aspx?ListGuid=${encodeURIComponent(`{${listId}}`)}&ItemId=${encodeURIComponent(itemId)}`;
  }

  private getDisplayEnd(event: ICustomEventsCalendarEvent): Date {
    const end = new Date(event.end.getTime());
    if (event.allDay && end.getTime() > event.start.getTime() &&
        end.getHours() === 0 && end.getMinutes() === 0 && end.getSeconds() === 0) {
      end.setDate(end.getDate() - 1);
    }
    return end;
  }

  private getEventMonth(event: ICustomEventsCalendarEvent): string {
    const start = event.start.toLocaleDateString(undefined, { month: 'short' });
    const end = this.getDisplayEnd(event).toLocaleDateString(undefined, { month: 'short' });
    return (start === end ? start : `${start}-${end}`).toUpperCase();
  }

  private getEventDay(event: ICustomEventsCalendarEvent): string {
    const start = event.start;
    const end = this.getDisplayEnd(event);
    const day = (date: Date): string => (`0${date.getDate()}`).slice(-2);
    return start.toDateString() === end.toDateString() ? day(start) : `${day(start)}-${day(end)}`;
  }

  private getEventTime(event: ICustomEventsCalendarEvent): string {
    if (event.allDay) { return 'All day'; }
    const options: Intl.DateTimeFormatOptions = { hour: 'numeric', minute: '2-digit' };
    const start = event.start.toLocaleTimeString([], options);
    const end = event.end.toLocaleTimeString([], options);
    if (event.start.toDateString() === event.end.toDateString()) { return `${start} - ${end}`; }
    const dateOptions: Intl.DateTimeFormatOptions = { month: 'short', day: 'numeric' };
    return `${event.start.toLocaleDateString([], dateOptions)}, ${start} - ${event.end.toLocaleDateString([], dateOptions)}, ${end}`;
  }

  private getFilteredEvents(): ICustomEventsCalendarEvent[] {
    const from = this.state.filterFrom.getTime();
    const to = this.state.filterTo ? new Date(this.state.filterTo.getTime()).setHours(23, 59, 59, 999) : Number.MAX_VALUE;
    return this.state.events.filter((event) =>
      event.end.getTime() >= from &&
      event.start.getTime() <= to &&
      (!this.state.selectedCategory || event.category === this.state.selectedCategory)
    );
  }

  private getVisibleEvents(filteredEvents: ICustomEventsCalendarEvent[]): ICustomEventsCalendarEvent[] {
    if (this.props.webpartMode !== WebPartMode.eventsMode) {
      return filteredEvents;
    }
    const count = parseInt(this.props.webpartEventsToShow, 10);
    return isNaN(count) || count < 1 ? filteredEvents : filteredEvents.slice(0, count);
  }

  public render(): React.ReactElement<IEventsProps> {
    const filteredEvents = this.getFilteredEvents();
    const events = this.getVisibleEvents(filteredEvents);
    const isExpanded = this.props.webpartMode !== WebPartMode.eventsMode;
    const categories: string[] = [];
    this.state.events.forEach((event) => {
      if (event.category && categories.indexOf(event.category) === -1) {
        categories.push(event.category);
      }
    });
    categories.sort((first, second) => first.localeCompare(second));
    const seeAllLink = (this.props.seeAllLink || '').trim();
    const canNavigate = this.props.webpartMode === WebPartMode.eventsMode &&
      /^(https?:\/\/|\/(?!\/))/i.test(seeAllLink);
    return (
      <section className={styles.customEvents3MGoModern}>
        <header className={styles.tileBar}>
          <div className={styles.titleGroup}>
            <h2 className={styles.tileTitle}>{this.props.webpartTitle || 'My Events'}</h2>
            <span className={styles.titleLine} />
          </div>
          {canNavigate && (
            <a className={styles.seeAll} href={seeAllLink}>
              See All
            </a>
          )}
        </header>
        {this.state.isError && <MessageBar messageBarType={MessageBarType.error}>{this.state.errorMessage}</MessageBar>}
        {!this.state.dataLoaded && <Spinner label="Loading subscribed events" />}
        {this.state.dataLoaded && !this.state.isError &&
          isExpanded && (
          <div className={styles.eventFilters}>
            <label className={styles.dateFilter}>
              <span>From</span>
              <input
                type="date"
                value={this.formatDateInput(this.state.filterFrom)}
                onChange={(event) => this.handleDateFilterChange('from', event.currentTarget.value)}
              />
            </label>
            <label className={styles.dateFilter}>
              <span>To</span>
              <input
                type="date"
                min={this.formatDateInput(this.state.filterFrom)}
                value={this.formatDateInput(this.state.filterTo)}
                onChange={(event) => this.handleDateFilterChange('to', event.currentTarget.value)}
              />
            </label>
            {categories.length > 0 && (
              <label className={styles.categoryFilter}>
                <span>Category</span>
                <select
                  value={this.state.selectedCategory}
                  onChange={(event) => this.setState({ selectedCategory: event.currentTarget.value })}
                >
                  <option value="">All categories</option>
                  {categories.map((category) => <option key={category} value={category}>{category}</option>)}
                </select>
              </label>
            )}
          </div>
        )}
        {this.state.dataLoaded && !this.state.isError && events.length === 0 && (
          <div className={styles.labelSection}>No upcoming events were found on your followed sites.</div>
        )}
        <div className={styles.eventsListContainer}>
          {events.map((event, index) => {
            const url = event.url || event.externalUrl || '#';
            const dateLabel = this.getEventMonth(event);
            const timeLabel = this.getEventTime(event);
            return (
              <a className={styles.eventCard} href={url} key={`${event.siteUrl}-${event.start.toISOString()}-${index}`}>
                <div className={styles.eventDateContainer}>
                  <span className={styles.eventMonth}>{dateLabel}</span>
                  <span className={styles.eventDay}>{this.getEventDay(event)}</span>
                </div>
                {this.props.showEventImages && event.BannerImageUrl && (
                  <img src={event.BannerImageUrl} alt="" width={64} height={48} style={{ objectFit: 'cover' }} />
                )}
                <div className={styles.eventDetails}>
                  <span className={styles.eventTitle}>{event.title}</span>
                  <span className={styles.eventTime}>{timeLabel}</span>
                  {isExpanded && event.location && <span className={styles.eventTime}>{event.location}</span>}
                </div>
              </a>
            );
          })}
        </div>
      </section>
    );
  }
}

interface IEventsErrorBoundaryState {
  error?: Error;
}

class EventsErrorBoundary extends React.Component<{ children?: React.ReactNode }, IEventsErrorBoundaryState> {
  public state: IEventsErrorBoundaryState = {};

  public static getDerivedStateFromError(error: Error): IEventsErrorBoundaryState {
    return { error };
  }

  public componentDidCatch(error: Error, info: React.ErrorInfo): void {
    console.error('ModernEvents render failed', error, info.componentStack);
  }

  public render(): React.ReactNode {
    if (this.state.error) {
      return (
        <MessageBar messageBarType={MessageBarType.error}>
          {this.state.error.message || String(this.state.error)}
        </MessageBar>
      );
    }
    return this.props.children;
  }
}

export default class SubscribedEvents extends React.Component<IEventsProps> {
  public render(): React.ReactElement {
    return (
      <EventsErrorBoundary>
        <SubscribedEventsView {...this.props} />
      </EventsErrorBoundary>
    );
  }
}