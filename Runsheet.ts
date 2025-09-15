import { readFileSync, renameSync, writeFileSync } from "fs";
import Config from "./Config";
import Job from "./Job";
import excel, { Workbook } from "exceljs";
import { capitaliseWords } from "./Helpers";
import JobBuilder from "./JobBuilder";
import Pickup from "./Pickup";

let styles: any;

export default async function createRunsheet(jobs: Job[]) {
  const wb = new excel.Workbook();
  await wb.xlsx.readFile(Config.runsheetTemplate);
  let ws = wb.getWorksheet(Config.runsheetTemplateSheetName);
  ws.getCell("A1").value = `${
    Config.shortDateSlash
  } – WILSON HOME DELIVERY RUN SHEET – ILLAWARRA – DRIVERS NAME: ${capitaliseWords(
    Config.driver
  )}`;
  ws.getCell("E34").value = `Warrawong ${
    Config.pickups.filter((pickup) => pickup.short === "WARRA")[0].count
  }`;
  ws.getCell("G34").value = `Shellharbour ${
    Config.pickups.filter((pickup) => pickup.short === "SHELL")[0].count
  }`;
  ws.getCell("J34").value = `Wollongong ${
    Config.pickups.filter((pickup) => pickup.short === "GONG")[0].count
  }`;
  ws.getCell("I34").value = `${JobBuilder.totalItems}`;
  deleteTimes(ws, jobs.length);
  moveBottom(ws, jobs.length);

  if (!readFileSync("./styles.json")) {
    styles = doStyles(ws);
    writeFileSync("./styles.json", JSON.stringify(styles));
  } else {
    styles = JSON.parse(String(readFileSync("./styles.json")));
  }

  for (let i = 0; i < jobs.length; i++) {
    // change all to this version
    const index = 4 + i;
    setCell(ws, `A${index}`, `${i + 1}. ${Config.shortDateSlash}`, "DATE");
    setCell(ws, `B${index}`, jobs[i].storeOfSale, "STOREOFSALE");
    setCell(ws, `C${index}`, jobs[i].reference, "REFERENCE");
    setCell(ws, `D${index}`, jobs[i].customerName, "CUSTOMERNAME");
    setCell(ws, `E${index}`, jobs[i].suburb, "SUBURB");
    // TVS
    setCell(ws, `F${index}`, jobs[i].tvs, "TVS");
    // White goods
    setCell(ws, `G${index}`, jobs[i].whitegoods, "WHITEGOODS");
    setCell(ws, `H${index}`, jobs[i].zone, "ZONE");
    setCell(ws, `I${index}`, jobs[i].itemCount, "NOITEMS");
    setCell(ws, `J${index}`, jobs[i].deliveryService, "DELIVERYSERVICE");
    setCell(ws, `K${index}`, jobs[i].xman, "XMAN");
    setCell(ws, `L${index}`, jobs[i].pickup, "PICKUP");
    ws.getCell(`M${index}`).value = jobs[i].eta.getRunsheetTimes();
  }
  // `${Config.runsheetFolder}/${Config.runSheetName}.xlsx`
  // 'runsheet.xlsx'
  wb.xlsx
    .writeFile(`${Config.runsheetFolder}/${Config.runSheetName}.xlsx`)
    .then(() => {
      console.log("Runsheet successfully created");
    })
    .catch((err) => {
      console.error("Error:", err);
    });
}

// TODO: Create infosheet similar to runsheet. Maybe add time of arrival to Job class

export async function createInfosheet(path: Array<Job | Pickup>) {
  const wb = new excel.Workbook();
  await wb.xlsx.readFile(Config.infosheetTemplate);
  let ws = wb.getWorksheet(Config.infosheetTemplateSheetName);
  ws.getCell("A1").value = `${
    Config.shortDateSlash
  } – WILSON HOME DELIVERY RUN SHEET – ILLAWARRA – DRIVERS NAME: ${capitaliseWords(
    Config.driver
  )}`;
  for (let i = 0; i < path.length; i++) {
    const curr = path[i];
    let date: Date = Config.date;
    date.setTime(date.getTime() + curr.timeToArrive * 1000);
    curr.eta = new Date(date);
    ws.getCell(`E${4 + i}`).value = date.getTimeString();
    ws.getCell(`F${4 + i}`).value = curr.timeSpent / 60;
    date.setTime(date.getTime() + curr.timeSpent * 1000);
    ws.getCell(`G${4 + i}`).value = date.getTimeString();
    if (curr instanceof Pickup) {
      ws.getCell(`D${4 + i}`).value = capitaliseWords(curr.short) + " Pickup";
    } else {
      ws.getCell(`A${4 + i}`).value = `${JobBuilder.jobs.indexOf(curr) + 1}. ${
        Config.shortDateSlash
      }`;
      ws.getCell(`B${4 + i}`).value = curr.customerName;
      ws.getCell(`C${4 + i}`).value = curr.phoneNumber;
      ws.getCell(`D${4 + i}`).value = curr.suburb;
      ws.getCell(`F${4 + i}`).value = curr.timeSpent / 60;
      ws.getCell(`I${4 + i}`).value = curr.specialInstructions;
    }
    if (i === path.length - 1) {
      ws.getCell(`D${4 + path.length}`).value = "Home";
      date.setTime(date.getTime() + JobBuilder.toHome * 1000);
      ws.getCell(`E${4 + path.length}`).value = date.getTimeString();
    }
  }

  // `${Config.runsheetFolder}/${Config.infoSheetName}.xlsx`
  // 'infosheet.xlsx'
  wb.xlsx
    .writeFile(`${Config.runsheetFolder}/${Config.infoSheetName}.xlsx`)
    .then(() => {
      console.log("Infosheet successfully created");
    })
    .catch((err) => {
      console.error("Error:", err);
    });
}

function moveBottom(ws: excel.Worksheet, len: number): void {
  const temp = new Array<excel.Cell>();
  for (let i = 0; i < 5; i++) {
    for (let j = 1; j < 14; j++) {
      temp.push(ws.getCell(34, j));
    }
    ws.spliceRows(34, 1);
  }

  for (let i = 0; i < 5; i++) {
    const shift = len + i + 7;
    for (let j = 1; j < 14; j++) {
      ws.getCell(shift, j).value = temp[0].value;
      ws.getCell(shift, j).style = temp[0].style;
      temp.shift();
    }
  }
}

function deleteTimes(ws: excel.Worksheet, len: number): void {
  for (let i = len + 4; ws.getCell(`M${i}`).value; i++) {
    ws.getCell(`M${i}`).value = null;
  }
}

function doStyles(ws: excel.Worksheet) {
  return {
    DATE: ws.getCell("A6").style,
    STOREOFSALE: ws.getCell("B6").style,
    REFERENCE: ws.getCell("C6").style,
    CUSTOMERNAME: ws.getCell("D6").style,
    SUBURB: ws.getCell("E6").style,
    TVS: ws.getCell("F6").style,
    WHITEGOODS: ws.getCell("G6").style,
    ZONE: ws.getCell("H6").style,
    NOITEMS: ws.getCell("I6").style,
    DELIVERYSERVICE: ws.getCell("J6").style,
    XMAN: ws.getCell("K6").style,
    PICKUP: ws.getCell("L6").style,
    TIME: ws.getCell("M6").style,
  };
}

/**
 * Sets the value of a cell to a new value and styles accordingly
 * @param ws excel worksheet to be changed
 * @param position coordinate of cell to be change
 * @param value value to go in cell
 * @param type [DATE, STOREOFSALE, REFERENCE, CUSTOMERNAME, SUBURB, TVS, WHITEGOODS,
 *              ZONE, NOITEMS, DELIVERYSERVICE, XMAN, PICKUP, TIME]
 * @returns excel worksheet after changes have been made
 */
function setCell(
  ws: excel.Worksheet,
  position: string,
  value: string | number,
  type:
    | "DATE"
    | "STOREOFSALE"
    | "REFERENCE"
    | "CUSTOMERNAME"
    | "SUBURB"
    | "TVS"
    | "WHITEGOODS"
    | "ZONE"
    | "NOITEMS"
    | "DELIVERYSERVICE"
    | "XMAN"
    | "PICKUP"
    | "TIME"
): void {
  ws.getCell(position).value = value;
  ws.getCell(position).style = styles[type];
}

export async function outputJobs(jobs: Job[]) {
  const outputPromise = jobs.map(async (job) => {
    const wb = new Workbook();
    await wb.xlsx.readFile(`${job.path}`);
    await wb.xlsx
      .writeFile(
        `${Config.jobsheetOutput}/${jobs.indexOf(job) + 1}. ${job.fileName}`
      )
      .then(() => {
        console.log(
          `${jobs.indexOf(job) + 1}. ${job.fileName} created successfully`
        );
      });
  });
  await Promise.all(outputPromise);
}

export async function moveJobs(jobs: Job[]) {
  jobs.map(async (job) => {
    renameSync(`${job.path}`, `${Config.inputFolders[1]}/${job.fileName}`);
  });
}
