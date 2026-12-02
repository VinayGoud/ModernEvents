import { IFollowedSiteItem } from './types';
import {MSGraphClientFactory,MSGraphClientV3} from '@microsoft/sp-http-msgraph';

interface IGraphSite {
    displayName?: string;
    webUrl?: string;
}

export class MSGraphService
{
    public static async getFollowedSitesByGraph(graphClientFactory : MSGraphClientFactory):Promise<IFollowedSiteItem[]>
    {
        interface IFollowedSitesResponse {
            value: IGraphSite[];
            '@odata.nextLink'?: string;
        }

        const client: MSGraphClientV3 = await graphClientFactory.getClient('3');
        const followedSites: IFollowedSiteItem[] = [];
        let nextLink: string | undefined = 'https://graph.microsoft.com/v1.0/me/followedSites?$top=999';

        while (nextLink) {
            const response = await client.api(nextLink).get() as IFollowedSitesResponse;
            (response.value || []).forEach((site: IGraphSite) => {
                if (site.webUrl) {
                    const name = site.displayName || site.webUrl;
                    followedSites.push({
                        Name: name,
                        Uri: site.webUrl,
                        LowerName: name.toLowerCase()
                    });
                }
            });
            nextLink = response['@odata.nextLink'];
        }

        return followedSites;
    }
}
