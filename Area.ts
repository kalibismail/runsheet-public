import fs from "fs";
import excel from "exceljs";
import prompt from "./Helpers";

export default class Area {
  private static _areas: Area[] = new Array<Area>();
  private static _suffixes: string[];
  private _address: string = String();
  private _suburb: string = String();
  private _zone: string = String();
  public status: number = 0;

  constructor(address: string);
  constructor(suburb: string, zone: string);
  constructor(arg1: string, arg2?: string) {
    if (arg2 == undefined) {
      this._address = arg1;
      this.extractArea();
    } else {
      this._suburb = arg1;
      this._zone = arg2;
    }
  }

  public static async initialise(): Promise<void> {
    if (this._areas.length === 0) {
      this._suffixes = String(fs.readFileSync("suffixes.txt"))
        .toUpperCase()
        .replace(/\r/g, "")
        .split("\n");
      this._areas = await this.getAreas();
    }
  }

  private static async getAreas(): Promise<Area[]> {
    const wb = new excel.Workbook();
    await wb.xlsx.readFile("store deliveries.xlsx");
    const ws = wb.getWorksheet("Sheet1");
    const areas: Area[] = new Array<Area>();
    for (let i = 2; ws.getCell(`G${i}`).value; i++) {
      const suburb = String(ws.getCell(`G${i}`).value).toUpperCase();
      areas.push(
        new Area(String(ws.getCell(`G${i}`).value), await Area.getZone(suburb))
      );
    }
    return areas;
  }

  private getZone(suburb: string): string {
    const areas = Area._areas.filter((area) => area.suburb === suburb);
    if (areas.length === 1) {
      return String(areas[0].zone);
    } else {
      console.log("Suburb not defined in database. ");
      const zone = prompt(`What zone is ${suburb}? `);
      this.addSuburb(suburb.toUpperCase(), zone);
      return zone;
    }
  }

  private static async getZone(suburb: string): Promise<string> {
    const wb = new excel.Workbook();
    await wb.xlsx.readFile("store deliveries.xlsx");
    const ws = wb.getWorksheet("Sheet1");
    for (let i = 2; ws.getCell(`G${i}`).value; i++) {
      if (String(ws.getCell(`G${i}`).value).toUpperCase() === suburb) {
        return String(ws.getCell(`H${i}`).value);
      }
    }
    return "0";
  }

  get suburb() {
    return this._suburb;
  }

  get zone() {
    return this._zone;
  }

  private async extractArea(): Promise<void> {
    let postSuffix: string = String();
    let suffixFound: boolean = false;
    let earliestSuffixIndex: number = this._address.length;
    for (const suffix of Area._suffixes) {
      if (
        this._address.includes(suffix) &&
        this._address.indexOf(suffix) < earliestSuffixIndex
      ) {
        earliestSuffixIndex = this._address.indexOf(suffix);
        postSuffix = this._address.slice(
          this._address.indexOf(suffix) + suffix.length + 1
        );
        suffixFound = true;
      }
    }
    if (!suffixFound) {
      // create global job json/global variable and find name/filename via address
      const errStr = `Suffix not found on address: ${this._address}. Check if street suffix is in suffixes file, if not please add to end of the file`;
      throw new Error(errStr);
    }
    const validAreas = Area._areas.filter((area) =>
      postSuffix.includes(area._suburb)
    );
    if (validAreas.length === 0) {
      console.log(`Suburb not found on address: ${this._address}`);
      this._suburb = prompt("What is the correct suburb? ");
      this.status = 1;
      this._zone = this.getZone(this._suburb);
      return;
    }
    let area = validAreas[0];
    validAreas.forEach((validArea) => {
      if (validArea._suburb.length > area._suburb.length) {
        area = validArea;
      }
    });
    this._suburb = area._suburb;
    this._zone = area._zone;
  }

  private async addSuburb(suburb: string, zone: string) {
    const wb = new excel.Workbook();
    await wb.xlsx.readFile("store deliveries.xlsx");
    const ws = wb.getWorksheet("Sheet1");
    let i = 2;
    while (ws.getCell(`G${i}`).value) {
      i++;
    }
    ws.getCell(`G${i}`).value = suburb;
    ws.getCell(`H${i}`).value = Number(zone);
    await wb.xlsx.writeFile("store deliveries.xlsx");
  }
}
