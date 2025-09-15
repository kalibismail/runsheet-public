import promptSync from "prompt-sync";
import Config from "./Config";
import Area from "./Area";
import JobBuilder from "./JobBuilder";
import createRunsheet, {
  createInfosheet,
  outputJobs,
  moveJobs,
} from "./Runsheet";
import { CellValue } from "exceljs";

export function findReturn(str: string): false | string {
  if (
    str.toUpperCase().includes("RETURN") ||
    str.toUpperCase().includes("FAULTY")
  ) {
    const pickup = Config.pickups.filter((pickup) =>
      str.includes(pickup.short)
    );
    if (pickup.length > 0) {
      return `Return to ${capitaliseWords(pickup[0].short)}`;
    }
  }
  return false;
}

declare global {
  interface Date {
    getTimeString(): string;
    getRunsheetTimes(): string;
  }
}

Date.prototype.getTimeString = function () {
  return (
    this.toLocaleTimeString().split(":").splice(0, 2).join(":") +
    this.toLocaleTimeString().split(" ").splice(1, 1)
  );
};

Date.prototype.getRunsheetTimes = function () {
  const first = this.toLocaleTimeString().split(":").splice(0, 2).join(":");
  const second = new Date(this);
  second.setHours(second.getHours() + 2);
  return `${first}-${second.getTimeString()}`;
};

export function getExcelString(value: CellValue): string {
  if (!value) {
    return String();
  }
  if (typeof value === "object" && "text" in value) {
    return String(value.text);
  }
  return String(value);
}

export default function prompt(message: string): string {
  const prompt = promptSync();
  return String(prompt(message)).toUpperCase();
}

export function capitaliseWords(str: string): string {
  let words = str.split(" ");
  words = words.map(function (word) {
    return word.charAt(0).toUpperCase() + word.slice(1).toLowerCase();
  });

  return words.join(" ");
}

export function trimJB(str: string): string {
  if (str.includes("JB")) {
    str = str.replace("JB", "");
  }
  if (str.includes("HIFI")) {
    str = str.replace("HIFI", "");
  }
  if (str.includes("HI FI")) {
    str = str.replace("HI FI", "");
  }
  if (str.includes("HI-FI")) {
    str = str.replace("HI-FI", "");
  }
  if (str.includes("HOME")) {
    str = str.replace("HOME", "");
  }
  if (str.includes("STORE")) {
    str = str.replace("STORE", "");
  }
  return str.trim();
}

export function isJB(str: string): boolean {
  return trimJB(str).split(" ").length < 3;
}

/**
 * Takes store and turns into shortened version of name (ie. SHELLHARBOUR to SHELL)
 * if not one of the stores, returns the input unchanged
 * @param store
 * @returns abbreviated store name
 */
export function shrinkStore(store: string): string {
  store = store.toUpperCase();
  const pickup = Config.pickups.filter((pickup) =>
    store.includes(pickup.short)
  );
  if (pickup.length > 0) {
    return pickup[0].short;
  }
  return store;
}

/**
 * Takes store and turns into expanded version of name (ie. SHELL to SHELLHARBOUR)
 * if not one of the stores, returns the input unchanged
 * @param store
 * @returns expanded store name
 */
export function expandStore(store: string): string {
  store = store.toUpperCase();
  const pickup = Config.pickups.filter((pickup) =>
    store.includes(pickup.short)
  );
  if (pickup.length > 0) {
    return pickup[0].shop;
  }
  return store;
}

async function doSetUp(): Promise<boolean> {
  await Config.initialise();
  await Area.initialise();
  return await JobBuilder.initialise();
}

export async function start(opt?: string) {
  if (!(await doSetUp())) {
    return;
  }
  opt = opt?.toUpperCase();
  if (opt === "DELETE") {
    await JobBuilder.removeJob();
    await JobBuilder.doOrder(false);
    await finish();
    await moveJobs(JobBuilder.jobs);
  } else if (opt === "FIX") {
    await JobBuilder.fixOrder();
    await JobBuilder.addJob();
    await JobBuilder.doOrder(false);
    await finish();
    await moveJobs(JobBuilder.jobs);
  } else {
    await JobBuilder.doOrder(true);
    await finish();
  }
}

async function finish() {
  await createInfosheet(JobBuilder.path);
  await createRunsheet(JobBuilder.jobs);
  await outputJobs(JobBuilder.jobs);
}
