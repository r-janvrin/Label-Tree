import { IAccessService } from './IAccessService';
import { WebPartContext } from '@microsoft/sp-webpart-base';
import { MSGraphClientV3 } from '@microsoft/sp-http';
import { get_list_items } from './QueryListService'

function storeMap(key: string, m: Map<string, boolean>): void{
  localStorage.setItem(key, JSON.stringify(Array.from(m)));
}

function getMap(key: string): Map<string, boolean>{
  try{
    const m_str = localStorage.getItem(key) ?? "[]"; //empty if nothing in cache
    const m = new Map<string, boolean>(JSON.parse(m_str));
    return m;
  } catch (error){
    console.error(error)
    console.log("Caught")
  }
  
  return new Map<string, boolean>();
}



export class AccessService implements IAccessService{
    private context: WebPartContext;

    constructor(context: WebPartContext) {
        this.context = context;
    }

    //Takes a list of group IDs and returns a map of each group and whether the user is in that group
    public async hasAccess(groupIds: string[]): Promise<{map: Map<string, boolean>, err: string}> {
        console.log(await get_list_items(this.context));
        const result = new Map<string, boolean>();
        const invalid_ids: Set<string> = new Set<string>();
        
        //by default, cache is expired
        const now = new Date();
        const cacheExpiry = JSON.parse(localStorage.getItem("cache:tree.access_expiry") ?? "0");
        const cachedUser = localStorage.getItem("cache:tree.activeUser") ?? "";
        const cacheMap = getMap("cache:tree.accessible_groups");

        const activeUser = this.context.pageContext.user.loginName;
    
        let cacheIsValid = Number(now.getTime()) < Number(cacheExpiry) && activeUser === cachedUser;
    
        
        for(let i=0; i<groupIds.length; i+=1){
            if(!cacheMap.has(groupIds[i])){
                cacheIsValid = false;
            }
        }
        if(cacheIsValid) return {map: cacheMap, err: ""};
    
        //Invalid Cache, requery permissions
        const client: MSGraphClientV3 = await this.context.msGraphClientFactory.getClient('3');

        const Query = async (chunk: string[]): Promise<void> => {
            let invalid = false;
            if(chunk.length === 0) return;
            
            const response = await client
            .api('/me/checkMemberGroups')
            .post({
                groupIds: chunk
            })
            .catch(() => {
                invalid = true;
            })
            if(invalid){
                if(chunk.length === 1) {//If 1 item failed, it must be the source of the error
                    console.error("Security Group ID is invalid:", chunk)
                    invalid_ids.add(chunk[0]);
                    return
                }
                await Promise.all([
                    Query(chunk.slice(0, chunk.length / 2)),
                    Query(chunk.slice(chunk.length / 2, chunk.length))
                ]);
                return;
            }
            //No error occured
            chunk.forEach((id) => result.set(id, response.value.indexOf(id) > -1));
        }
        //Maximum batch for checkMemberGroups API is 20
        const chunkSize = 20;
        const queries: Promise<void>[] = []
        for(let i = 0; i< groupIds.length; i+= chunkSize){
            const chunkIds = groupIds.slice(i, i + chunkSize);
            queries.push(Query(chunkIds));
            
            continue;
        }
        await Promise.all(queries);
    
        //cache results so we don't overload the API
        storeMap("cache:tree.accessible_groups", result);
        //Cache expires in 15 minutes
        localStorage.setItem("cache:tree.access_expiry", JSON.stringify(now.getTime() + 15 * 60 * 1000)) 
        localStorage.setItem("cache:tree.activeUser", activeUser);
        return {map: result, err: invalid_ids.size > 0 ? `Invalid Security Ids: [${Array.from(invalid_ids)}]. Some permissions may be unable to load.` : ""};
    }
}

