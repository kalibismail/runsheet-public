import fs from "fs";
import prompt from "./Helpers";
import Pickup from "./Pickup";

export default class Config {
  private static _date: Date;
  private static _driver: string = String("GRANT");
  public static readonly reqFolders: string[] =
    //  First is quick input files, second is where they are stored after use, can be read from there aswell
    //  third is output for jobsheet, fourth is output for runsheets
    [
      "Hot Folder",
      "Job Sheets In",
      "Job Sheets Out",
      "Runsheets",
      "./Addons",
      "toFix",
    ];

  // MUST ADD THIS FOR PROGRAM TO WORK
  public static office = "HIDDEN FOR PRIVACY REASONS";
  public static pickups: Pickup[] = [
    new Pickup(
      "SHELLHARBOUR",
      "Lamerton Cres, Shellharbour City Centre NSW 2529, Australia",
      "SHELL",
      20
    ),
    new Pickup(
      "WARRAWONG",
      "Bayview Centre, Tenancy 4/86 King St, Warrawong NSW 2502, Australia",
      "WARRA",
      10
    ),
    new Pickup(
      "WOLLONGONG",
      "Richardson Ln, Wollongong NSW 2500, Australia",
      "GONG",
      20
    ),
    new Pickup(
      "NOWRA",
      "T07/190-198 Princes Hwy, South Nowra NSW 2541, Australia",
      "NOWRA",
      10
    ),
  ];
  public static readonly jobsheetTemplate: string = "Template.xlsx";
  public static readonly runsheetTemplate: string = "Runsheet - Template.xlsx";
  public static readonly runsheetTemplateSheetName: string = "Runsheet";
  public static readonly infosheetTemplate: string =
    "Infosheet - Template.xlsx";
  public static readonly infosheetTemplateSheetName: string = "Infosheet";
  public static readonly runsheetFolder: string = this.reqFolders[3];
  public static DELIVERY_ONLY_TIME = 5;
  public static UNPACK_TIME = 10;
  public static PREMIUM_TIME = 15;

  public static async initialise() {
    const currentDate = new Date();
    currentDate.setDate(currentDate.getDate() + 1);
    currentDate.setHours(9, 0, 0, 0);
    this._date = currentDate;
    await this.doAdjustments();
    this.reqFolders.forEach((folder) => {
      if (!fs.existsSync(folder)) {
        fs.mkdirSync(folder);
      }
    });
    if (!fs.existsSync(`${this.reqFolders[1]}/${this.jbFolder}`)) {
      fs.mkdirSync(`${this.reqFolders[1]}/${this.jbFolder}`);
    } else {
      const files = fs.readdirSync(`${this.reqFolders[1]}/${this.jbFolder}`);
      files.forEach((file) =>
        fs.rmSync(`${this.reqFolders[1]}/${this.jbFolder}/${file}`)
      );
    }
    if (!fs.existsSync(`${this.reqFolders[2]}/${this.jbFolder}`)) {
      fs.mkdirSync(`${this.reqFolders[2]}/${this.jbFolder}`);
    } else {
      const files = fs.readdirSync(`${this.reqFolders[2]}/${this.jbFolder}`);
      files.forEach((file) =>
        fs.rmSync(`${this.reqFolders[2]}/${this.jbFolder}/${file}`)
      );
    }
  }

  private static async doAdjustments(): Promise<string | void> {
    let adjust = prompt("Would you like to make adjustments? Y/N ");
    while (adjust.toUpperCase() === "Y") {
      let changes = prompt(
        "What adjustments would you like to make? (type help to display all options) "
      );
      if (changes === "DATE" || changes === "D") {
        const dateInput: string = prompt(
          "What would you like to change the date to? "
        );
        let newDate: number[] = [];
        if (dateInput.includes("/")) {
          newDate = dateInput.split("/").map((number) => Number(number));
        } else if (dateInput.includes(".")) {
          newDate = dateInput.split(".").map((number) => Number(number));
        }
        if (newDate.length === 0 || newDate.length > 3) {
          console.log("Invalid Date");
        } else if (newDate.length === 2) {
          this._date.setDate(newDate[0]);
          this._date.setMonth(newDate[1] - 1);
        } else {
          this._date.setDate(newDate[0]);
          this._date.setMonth(newDate[1] - 1);
          newDate[2] >= 2023
            ? this._date.setFullYear(newDate[2])
            : this._date.setFullYear(newDate[2] + 2000);
        }
      } else if (changes === "TIME" || changes === "T") {
        let timeInput = prompt(
          "What would you like to change the start time to? (E.G 11:00) (24hr time) "
        );
        const newTime: number[] = timeInput
          .split(":")
          .map((number) => Number(number));
        if (newTime.length === 0 || newTime.length > 2) {
          console.log("Invalid Time");
        }
        if (newTime.length === 1) {
          this._date.setHours(newTime[0]);
        } else if (newTime.length === 2) {
          this._date.setHours(newTime[0], newTime[1]);
        }
      } else if (changes === "DRIVER") {
        this._driver = prompt("Who would you like to make the driver? ");
      } else if (changes === "EXIT" || changes === "E") {
        adjust = "N";
        break;
      } else if (changes === "HELP" || changes === "H") {
        console.log("The options are: ");
        console.log("DATE - Change the date on the runsheet");
        console.log("TIME - Change the start time");
        console.log("DRIVER - Change the driver of the truck");
        console.log("EXIT - No longer wish to make changes");
      } else {
        console.log("Unrecognised input.");
        console.log("The options are: ");
        console.log("DATE - Change the date on the runsheet");
        console.log("TIME - Change the start time");
        console.log("DRIVER - Change the driver of the truck");
        console.log("EXIT - No longer wish to make changes");
      }
    }
    return;
  }

  static get date(): Date {
    return Config._date;
  }

  static get driver(): string {
    return Config._driver;
  }

  static get shortDateSlash(): string {
    return `${this._date.getDate()}/${this._date.getMonth() + 1}/${
      this._date.getFullYear() - 2000
    }`;
  }

  static get longDateSlash(): string {
    return `${this._date.getDate()}/${
      this._date.getMonth() + 1
    }/${this._date.getFullYear()}`;
  }

  static get shortDateDot(): string {
    return `${this._date.getDate()}.${this._date.getMonth() + 1}.${
      this._date.getFullYear() - 2000
    }`;
  }

  static get longDateDot(): string {
    return `${this._date.getDate()}.${
      this._date.getMonth() + 1
    }.${this._date.getFullYear()}`;
  }

  static get shortDateDash(): string {
    return `${this._date.getDate()}-${this._date.getMonth() + 1}-${
      this._date.getFullYear() - 2000
    }`;
  }

  static get longDateDash(): string {
    return `${this._date.getDate()}-${
      this._date.getMonth() + 1
    }-${this._date.getFullYear()}`;
  }

  static get jbFolder(): string {
    return `Jb ${this.longDateDot}`;
  }

  static get inputFolders(): string[] {
    return [this.reqFolders[0], `${this.reqFolders[1]}/${this.jbFolder}`];
  }

  static get runSheetName(): string {
    return `Runsheet ${this.longDateDash}`;
  }

  static get infoSheetName(): string {
    return `Infosheet ${this.longDateDash}`;
  }
  static get jobsheetOutput(): string {
    return `${this.reqFolders[2]}/${this.jbFolder}`;
  }
}
