import * as React from 'react';
import * as ReactDom from 'react-dom';
import { Version } from '@microsoft/sp-core-library';
import {
  IPropertyPaneConfiguration,
  PropertyPaneChoiceGroup,
  PropertyPaneDropdown,
  PropertyPaneTextField,
  PropertyPaneToggle
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { IReadonlyTheme, ThemeProvider } from '@microsoft/sp-component-base';
import { DateRange, WebPartMode } from '../Shared/Service/types';
import { IEventsProps } from './components/IModernEventsProps';
import SubscribedEvents from './components/SubscribedEvents';

interface ISubscribedEventsWebPartProps {
  description: string;
  webpartTitle: string;
  webpartEventsToShow: string;
  webpartDateRange: DateRange;
  seeAllLink: string;
  webpartMode: WebPartMode;
  From: Date;
  To: Date;
  showEventImages: boolean;
  useGraphToggle: boolean;
}

export default class SubscribedEventsWebPart extends BaseClientSideWebPart<ISubscribedEventsWebPartProps> {
  private themeProvider!: ThemeProvider;
  private themeVariant: IReadonlyTheme | undefined;
  private isDarkTheme = false;

  protected async onInit(): Promise<void> {
    await super.onInit();
    if (!this.properties.webpartTitle) {
      this.properties.webpartTitle = 'My Events';
    }
    if (!this.properties.webpartEventsToShow) {
      this.properties.webpartEventsToShow = '5';
    }
    if (this.properties.webpartDateRange === undefined) {
      this.properties.webpartDateRange = DateRange.OneWeek;
    }
    if (this.properties.webpartMode === undefined) {
      this.properties.webpartMode = WebPartMode.eventsMode;
    }
    if (this.properties.showEventImages === undefined) {
      this.properties.showEventImages = false;
    }
    if (this.properties.useGraphToggle === undefined) {
      this.properties.useGraphToggle = false;
    }
    this.properties.From = this.properties.From || new Date();
    this.properties.To = this.properties.To || this.getDefaultEndDate();

    this.themeProvider = this.context.serviceScope.consume(ThemeProvider.serviceKey);
    this.themeVariant = this.themeProvider.tryGetTheme();
    this.isDarkTheme = !!this.themeVariant?.isInverted;
  }

public render(): void {
  console.log('My Events: render started');
    console.log('MY EVENTS DEBUG VERSION 2');

  try {
    const now = new Date();

    console.log('My Events: preparing props');

    const props: IEventsProps = {
      description: this.properties.description || '',
      isDarkTheme: this.isDarkTheme,
      environmentMessage: '',
      hasTeamsContext: !!this.context.sdks?.microsoftTeams,
      userDisplayName: this.context.pageContext.user.displayName,
      context: this.context,
      themeVariant: this.themeVariant,
      webpartTitle: this.properties.webpartTitle,
      webpartCategory: 'Subscribed events',
      seeAllLink: this.properties.seeAllLink || '',
      webpartDateRange: this.properties.webpartDateRange,
      Start: this.properties.From || now,
      End: this.properties.To || this.getDefaultEndDate(),
      webpartEventsToShow: this.properties.webpartEventsToShow,
      From: this.properties.From || now,
      To: this.properties.To || this.getDefaultEndDate(),
      updateProperty: (value: string) => {
        this.properties.webpartTitle = value;
      },
      showEventImages: this.properties.showEventImages,
      displayMode: this.displayMode,
      clientWidth: this.domElement.clientWidth,
      spinValue: 0,
      webpartMode: this.properties.webpartMode,
      UILanguage:
        this.context.pageContext.cultureInfo?.currentUICultureName || 'en-us',
      useGraphToggle: this.properties.useGraphToggle,
      isCommunityHub: false,
      news3mgoSites: [],
      ras3mgoSites: [],
      siteUrl: this.context.pageContext.web.absoluteUrl
    };

    console.log('My Events: props prepared');
    console.log('My Events: component', SubscribedEvents);

    const element: React.ReactElement<IEventsProps> =
      React.createElement(SubscribedEvents, props);

    console.log('My Events: element created');

    ReactDom.render(element, this.domElement);

    console.log('My Events: render completed');

  } catch (error) {
    console.error('My Events: RENDER FAILED', error);

    if (error instanceof Error) {
      console.error('My Events: error message', error.message);
      console.error('My Events: error stack', error.stack);
    }

    this.domElement.textContent =
      'My Events failed to render. Check browser console.';
  }
}

protected onThemeChanged(
  currentTheme: IReadonlyTheme | undefined
): void {
  if (!currentTheme) {
    return;
  }

  this.themeVariant = currentTheme;
  this.isDarkTheme = !!currentTheme.isInverted;
}
  protected onDispose(): void {
    ReactDom.unmountComponentAtNode(this.domElement);
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    return {
      pages: [{
        header: { description: 'Configure subscribed events' },
        groups: [{
          groupName: 'Events',
          groupFields: [
            PropertyPaneTextField('webpartTitle', { label: 'Title' }),
            PropertyPaneChoiceGroup('webpartMode', {
              label: 'Display mode',
              options: [
                { key: WebPartMode.eventsMode, text: 'Events' },
                { key: WebPartMode.seeAllEventsMode, text: 'See all events' }
              ]
            }),
            PropertyPaneDropdown('webpartDateRange', {
              label: 'Date range',
              selectedKey: this.properties.webpartDateRange,
              options: [
                { key: DateRange.AllUpcoming, text: 'All upcoming' },
                { key: DateRange.OneWeek, text: 'One week' },
                { key: DateRange.TwoWeeks, text: 'Two weeks' },
                { key: DateRange.Month, text: 'One month' },
                { key: DateRange.Quarter, text: 'One quarter' }
              ]
            }),
              PropertyPaneTextField('seeAllLink', {
    label: 'See All Events Link',
    description: 'Enter the destination page URL.',
    placeholder: 'https://'
  }),
            PropertyPaneTextField('webpartEventsToShow', {
              label: 'Events to show',
              description: 'Enter All or a positive number. Defaults to 5.'
            }),
            PropertyPaneToggle('showEventImages', { label: 'Show event images' }),
            PropertyPaneToggle('useGraphToggle', { label: 'Use Microsoft Graph for followed sites' })
          ]
        }]
      }]
    };
  }

  private getDefaultEndDate(): Date {
    const end = new Date();
    end.setDate(end.getDate() + 7);
    return end;
  }
}