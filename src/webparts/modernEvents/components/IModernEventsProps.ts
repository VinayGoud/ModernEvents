import { WebPartContext } from "@microsoft/sp-webpart-base";
import { IReadonlyTheme } from '@microsoft/sp-component-base';
import { DateRange, WebPartMode } from "../../Shared/Service/types";
import { DisplayMode } from "@microsoft/sp-core-library";

export interface IEventsProps {
  description: string;
  isDarkTheme: boolean;
  environmentMessage: string;
  hasTeamsContext: boolean;
  userDisplayName: string;
  context: WebPartContext;
  themeVariant?: IReadonlyTheme;
  webpartTitle: string;
  webpartCategory: string;
  webpartDateRange: DateRange | undefined;
  Start: Date;
  End: Date;
  webpartEventsToShow: string;
  From: Date;
  To: Date;
  updateProperty: (value: string) => void;
  showEventImages: boolean;
  displayMode: DisplayMode;
  clientWidth: number;
  seeAllLink: string;
  spinValue: number;
  webpartMode: WebPartMode;
  UILanguage: string;
  useGraphToggle: boolean;
  isCommunityHub: boolean;
  news3mgoSites: string[];
  ras3mgoSites: string[];
  siteUrl: string;
}