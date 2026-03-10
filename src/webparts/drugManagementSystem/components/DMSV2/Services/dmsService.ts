/* eslint-disable @typescript-eslint/no-explicit-any */
import Service from '../../../../Service/Service';

export class DmsService {
  constructor(private readonly service: Service) {}

  public getItems(listName: string): Promise<any[]> {
    const svc = this.service as any;
    if (typeof svc.getItems === "function") {
      return svc.getItems(listName);
    }
    return svc.getAllItems({ listName, top: 5000 });
  }

  public addItem(listName: string, payload: any): Promise<any> {
    return this.service.createItem(payload, listName);
  }

  public updateItem(listName: string, id: number, payload: any): Promise<any> {
    return this.service.updateItem(payload, listName, id);
  }

  public deleteItem(listName: string, id: number): Promise<any> {
    return this.service.deleteItem(listName, id);
  }
}
