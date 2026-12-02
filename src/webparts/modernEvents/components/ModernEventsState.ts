import { ICustomEventsCalendarEvent, ErrorTypes, IFollowedSiteItem } from '../../Shared/Service/types';

export interface IEventsState {
    searchText: string;
    events: ICustomEventsCalendarEvent[];
    itemsCount: number;
    userLang: string;
    dataLoaded: boolean;
    filter: string;
    currentPage: number;
    date: Date;
    from: Date;
    to: Date;
    minDate: Date;
    ErrorType: ErrorTypes;
    isError: boolean;
    errorMessage: string;
    followedSites : IFollowedSiteItem[];
}