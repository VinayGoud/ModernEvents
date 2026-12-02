import {SPHttpClient} from '@microsoft/sp-http';
import { IFollowedSiteItem,IFollowed } from './types';
export class SocialAPIFollowedSitesService{

    public static getFollowedSites(client:SPHttpClient,url:string):Promise<IFollowedSiteItem[]>
    {
        const apiUrl = `${url}/_api/social.following/my/followed(types=4)`;
        return new Promise<IFollowedSiteItem[]>((resolve,reject)=>{
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            client.get(apiUrl,SPHttpClient.configurations.v1).then((response:any)=>{
                if(response.ok)
                {
                    response
                    .json()
                    .catch(
                        // eslint-disable-next-line @typescript-eslint/no-explicit-any
                        (error:any) =>
                        {
                            console.log(error);
                            reject(error);
                        }
                    )
                    .then(
                        (data:IFollowed)=>
                        {
                            if(data && data.value)
                            {
                                resolve(data.value);
                            }
                            if (data && data.error) {
                                // Error occured while fetching personal sites
                                console.log("error occurred while fetching followed sites. "+data.error);
                            reject(data.error);
                            }
                            else{
                            resolve([]);
                            }
                        }
                    )
                    .catch(
                        // eslint-disable-next-line @typescript-eslint/no-explicit-any
                        (error:any) =>
                        {
                            console.log(error);
                            reject(error);
                        }
                    );
                }
                else{
                    reject("an error occured while fetching data");
                }
            // eslint-disable-next-line @typescript-eslint/no-explicit-any
            }).catch((error:any)=>{
                reject(error);
            });

        });
    }
}
