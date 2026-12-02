export enum DateRange {
  OneWeek,
  TwoWeeks,
  Month,
  Quarter,
  AllUpcoming,
  SelectDateRange
}

export enum WebPartMode {
  eventsMode,
  seeAllEventsMode
}

export enum ErrorTypes {
  InvalidDateRange,
  None
}
interface ILanguagesDictionary {
  [key: string]: string;
}

export const LanguagesDictionary: ILanguagesDictionary = {
  'es-es': 'es',
  'en-us': 'en',
  'zh-chn': 'zh-chn',
  'zh-cht': 'zh-cht',
  'nl-nl': 'nl',
  'fr-fr': 'fr',
  'de-de': 'de',
  'it-it': 'it',
  'ja-jp': 'ja',
  'ko-kr': 'ko',
  'pl-pl': 'pl',
  'pt-br': 'pt-br',
  'ru-ru': 'ru',
  'sv-se': 'sv',
  'th-th': 'th'
}
export enum DateBoxSize {
  Small,
  Medium
}

export interface ICustomEventsCalendarEvent {
  title: string;
  start: Date;
  end: Date;
  url: string | undefined;
  allDay: boolean;
  category: string | undefined;
  description: string | undefined;
  location: string | undefined;
  BannerImageUrl: string | undefined;
  siteName: string | undefined;
  siteUrl: string | undefined;
  externalUrl: string | undefined;
}
export interface IFollowedSiteItem {
  Name: string;
  Uri: string;
  LowerName: string;
}
export interface IFollowed {
  '@odata.context': string;
  error?: IErrorMessage;
  value: IFollowedSiteItem[];
}
export interface IErrorMessage {
  code: string;
  message: string;
}
