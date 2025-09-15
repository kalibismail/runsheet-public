import Job from "./Job";
import Place from "./Place";

export default class Pickup implements Place {
  public shop: string = String();
  public address: string = String();
  public short: string = String();
  public count: number = 0;
  public jobs: Job[] = [];

  // seconds
  public timeToArrive: number = 0;
  public _timeSpent: number = 0;
  public eta: Date = new Date();

  constructor(shop: string, address: string, short: string, timeSpent: number) {
    this.shop = shop;
    this.address = address;
    this.short = short;
    this._timeSpent = timeSpent * 60;
  }

  public get timeSpent(): number {
    return this._timeSpent + 2 * 60 * this.count;
  }
}
