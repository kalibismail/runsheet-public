import Job from "./Job";
import Product from "./Product";
import fs, { readdirSync } from "fs";
import Config from "./Config";
import excel, { Workbook } from "exceljs";
import prompt, {
  capitaliseWords,
  findReturn,
  trimJB,
  getExcelString,
} from "./Helpers";
import Map, { legsReturn } from "./Map";
import Pickup from "./Pickup";

export default class JobBuilder {
  private static originalJobs: Job[] = [];
  private static combinedJobsCount: number = 0;
  private static _jobs: Job[] = [];
  private static _path: Array<Job | Pickup> = [];
  public static _filenames: string[] = [];
  public static inputFolder: string = String();
  private static addonFolder = Config.reqFolders[4];
  public static sheetNames: string[] = [
    "Home Delivery Form - NSW",
    "Pre Delivery Customer Questions",
    "Proof of Delivery - Job Sheet",
  ];
  private static toFixFolder = Config.reqFolders[5];
  public static totalItems: number = 0;
  public static toHome: number = 0;

  /**
   * Initialises everything necessary in the JobBuilder class.
   * Ignores unecessary meta files
   * Identifies wrong file types
   * Reads all Jobs and compliles into a static Array
   *
   * @returns true if every address is validated, false otherwise
   */
  public static async initialise(): Promise<boolean> {
    // MOVE FILES TO JB IN FOLDER AND PRIORITISE HOT FOLDER
    for (const inputFolder of Config.inputFolders) {
      let inputFiles = fs.readdirSync(inputFolder);
      if (inputFiles.includes(".DS_Store")) {
        inputFiles.splice(inputFiles.indexOf(".DS_Store"), 1);
      }
      if (
        inputFiles.filter((file) => file.endsWith(".xlsx")).length ===
        inputFiles.length
      ) {
        inputFiles = inputFiles.filter((file) => file.endsWith(".xlsx"));
      } else {
        const wrong = inputFiles.filter((file) => !file.endsWith(".xlsx"));
        const err = `Wrong file type for: \n${wrong.join(", ")}`;
        throw new Error(err);
      }

      if (inputFiles.length !== 0) {
        this.inputFolder = inputFolder;
        this._filenames = inputFiles;
        break;
      }
    }
    if (this._filenames.length === 0) {
      throw new Error("No files in Hot Folder");
    }
    const jobSheetPromises = this._filenames.map(
      async (file) => await this.readFile(`${this.inputFolder}/${file}`)
    );
    const jobs = await Promise.all(jobSheetPromises);
    console.log("All jobs read successfully");
    this._jobs.push(...jobs);

    const addresses = jobs.map((job) => job.address);
    const duplicateAddresses = [
      ...new Set(
        addresses.filter(
          (address, index) => addresses.indexOf(address) !== index
        )
      ),
    ];
    let duplicates = duplicateAddresses.map((address) =>
      this._jobs.filter((job) => job.address === address)
    );
    let duplicateNamesArray = duplicates.map((jobs) =>
      jobs.map((job) => job.customerName)
    );
    duplicateNamesArray = duplicateNamesArray.filter(
      (names) => names.filter((name) => names[0] === name).length > 1
    );
    const duplicateNames = duplicateNamesArray.map((names) => names[0]);
    duplicates = duplicates.filter(
      (jobs) =>
        jobs.filter((job) => duplicateNames.includes(job.customerName)).length
    );
    if (duplicates.length > 0) {
      const duplicatePromises = duplicates.map(async (jobs) => {
        await JobBuilder.combineJobs(jobs);
      });
      await Promise.all(duplicatePromises);
    }

    if (this._jobs.filter((job) => job.address === "").length > 0) {
      console.error("Error: Google maps address check failed");
      return false;
    }
    this.originalJobs = [...jobs];
    return true;
  }

  /**
   * Reads excel jobsheet and converts into an instance of a Job class
   * @param file String of file path.
   *
   * @returns Instance of the Job class that was just created.
   */
  private static async readFile(file: string) {
    const wb = new excel.Workbook();
    await wb.xlsx.readFile(`${file}`);
    const worksheets = wb.worksheets.map((worksheet) => worksheet.name);
    const ws = worksheets.includes(this.sheetNames[0])
      ? wb.getWorksheet(this.sheetNames[0])
      : wb.getWorksheet(worksheets[0]);
    const reference: string = getExcelString(ws.getCell("C2").value);
    const storeOfSale: string = getExcelString(ws.getCell("C6").value);
    const pickupAddress: string = getExcelString(ws.getCell("C7").value);
    const deliveryAddress: string = getExcelString(ws.getCell("C8").value);
    const customerName: string = getExcelString(ws.getCell("C9").value);
    const phoneNumber: string = getExcelString(ws.getCell("C10").value);
    const secPhoneNumber: string = getExcelString(ws.getCell("C11").value);
    const specialInstructions: string = getExcelString(ws.getCell("C12").value);

    const deliveryService: string = JobBuilder.findDeliveryService(
      String(ws.getCell("C13").value).toUpperCase(),
      Boolean(ws.getCell("D26").value),
      Boolean(ws.getCell("E26").value),
      Boolean(ws.getCell("G26").value)
    );
    const products: Product[] = [];
    for (let i: number = 0; ws.getCell(`D${16 + i}`).value && i < 10; i++) {
      const model =
        ws.getCell(`B${16 + i}`).value !== "NULL"
          ? String(ws.getCell(`B${16 + i}`).value)
          : String();
      const sku =
        ws.getCell(`C${16 + i}`).value !== "NULL"
          ? String(ws.getCell(`C${16 + i}`).value)
          : String();
      const description = String(ws.getCell(`D${16 + i}`).value);
      const qty = Math.max(Number(ws.getCell(`E${16 + i}`).value), 1);
      const weight = Number(ws.getCell(`F${16 + i}`).value);
      const length =
        ws.getCell(`G${16 + i}`).value !== "NULL"
          ? Number(ws.getCell(`G${16 + i}`).value)
          : 0;
      const height =
        ws.getCell(`H${16 + i}`).value !== "NULL"
          ? Number(ws.getCell(`H${16 + i}`).value)
          : 0;
      const width =
        ws.getCell(`I${16 + i}`).value !== "NULL"
          ? Number(ws.getCell(`I${16 + i}`).value)
          : 0;
      products.push(
        new Product(model, sku, description, qty, weight, length, height, width)
      );
    }
    const job = new Job(
      file,
      reference,
      storeOfSale,
      pickupAddress,
      deliveryAddress,
      customerName,
      phoneNumber,
      secPhoneNumber,
      specialInstructions,
      deliveryService,
      products
    );
    await job.buildMapsAddress();
    // job.buildSuburb();
    return job;
  }

  /**
   * Inserts job into user given place in the Jobs static array.
   *
   * @returns Promise of Jobs array.
   */
  public static async addJob(): Promise<Job[]> {
    const addons = readdirSync(this.addonFolder).filter((file) =>
      file.endsWith(".xlsx")
    );
    for (const file of addons) {
      this.printJobs();
      const job = await this.readFile(`${this.addonFolder}/${file}`);
      let index = Number(
        prompt(
          `Before which number job should ${job.customerName} - ${job.suburb} - ${job.pickup} be placed? `
        )
      );
      while (index < 0 || index > JobBuilder.jobs.length + 1) {
        console.log("invalid");
        index = Number(
          prompt(
            `Before which number job should ${job.customerName} - ${job.suburb} - ${job.pickup} be placed? `
          )
        );
      }
      this._jobs = [
        ...this._jobs.slice(0, index - 1),
        job,
        ...this._jobs.slice(index - 1),
      ];
      // renameSync(`${this.addonFolder}/${file}`, `${this.inputFolder}/${file}`)
    }
    return this._jobs;
  }

  private static async combineJobs(jobs: Job[]) {
    const reference: string =
      jobs[0].reference.toUpperCase() === jobs[1].reference.toUpperCase()
        ? jobs[0].reference
        : `${jobs[0].reference} & ${jobs[1].reference}`;
    const customerName =
      jobs[0].customerName.toUpperCase() === jobs[1].customerName.toUpperCase()
        ? jobs[0].customerName
        : `${jobs[0].customerName} & ${jobs[1].customerName}`;
    const filename: string = `${Config.reqFolders[0]}/${reference} - ${customerName}.xlsx`;
    const storeOfSale: string = jobs[0].storeOfSale;
    const pickupAddress = jobs
      .reduce((total, job) => total + " " + trimJB(job.pickupAddress), "")
      .trim();
    const deliveryAddress = jobs[0].deliveryAddress;
    const phoneNumber = jobs[0].phoneNumber;
    const secPhoneNumber = jobs[0].secPhoneNumber;
    const specialInstructions = jobs[0].specialInstructions;
    const products: Product[] = [];
    jobs.map((job) =>
      job.products.map((product) => {
        product._description += ` (${job.pickup.charAt(0)})`;
        products.push(product);
      })
    );
    let deliveryService: string;
    const isPremium = jobs.filter((job) =>
      job.deliveryService.includes("PREMIUM")
    );
    const isUnpack = jobs.filter((job) =>
      job.deliveryService.includes("UNPACK")
    );
    if (isPremium.length) {
      deliveryService = isPremium[0].deliveryService;
    } else if (isUnpack.length) {
      deliveryService = isUnpack[0].deliveryService;
    } else {
      deliveryService = jobs[0].deliveryService;
    }
    const combined = new Job(
      filename,
      reference,
      storeOfSale,
      pickupAddress,
      deliveryAddress,
      customerName,
      phoneNumber,
      secPhoneNumber,
      specialInstructions,
      deliveryService,
      products
    );
    combined._mapsAddress = jobs[0].address;
    await JobBuilder.deleteJob(jobs);
    JobBuilder.jobs.push(combined);
    JobBuilder._filenames.push(combined.fileName);
    await JobBuilder.createJobsheet(combined);
    this.combinedJobsCount += jobs.length - 1;
  }

  public static async createJobsheet(job: Job) {
    const wb = new excel.Workbook();
    await wb.xlsx.readFile(Config.jobsheetTemplate);
    const ws = wb.getWorksheet(this.sheetNames[0]);
    // Reference
    ws.getCell("C2").value = job.reference;
    // Store of Sale
    ws.getCell("C6").value = job.storeOfSale;
    // Pickup Address
    ws.getCell("C7").value = job.pickupAddress;
    // Delivery Address
    ws.getCell("C8").value = job.deliveryAddress;
    // Customer Name
    ws.getCell("C9").value = job.customerName;
    // Phone Number
    ws.getCell("C10").value = job.phoneNumber;
    // Secondary Phone Number
    ws.getCell("C11").value = job.secPhoneNumber;
    // Special Instructions
    ws.getCell("C12").value = job.specialInstructions;
    // Delivery Service
    ws.getCell("C13").value = job.deliveryService;
    // Products
    for (let i: number = 0; i < 10 && i < job.products.length; i++) {
      ws.getCell(`B${16 + i}`).value = job.products[i].model;
      ws.getCell(`C${16 + i}`).value = job.products[i].sku;
      ws.getCell(`D${16 + i}`).value = job.products[i].description;
      ws.getCell(`E${16 + i}`).value = job.products[i].qty;
      ws.getCell(`F${16 + i}`).value = job.products[i].weight;
      ws.getCell(`G${16 + i}`).value = job.products[i].length;
      ws.getCell(`H${16 + i}`).value = job.products[i].height;
      ws.getCell(`I${16 + i}`).value = job.products[i].width;
    }
    await wb.xlsx
      .writeFile(`${job.path}`)
      .then(() => console.log(`${job.fileName} created successfully`));
  }

  /**
   * Removes Job from static Jobs array.
   *
   * @returns Promise of Jobs array.
   */
  public static async removeJob(): Promise<Job[]> {
    let moreJobsToRemove = true;
    while (moreJobsToRemove) {
      this.printJobs();
      const indexToRemove = Number(
        prompt("What number job would you like to remove? ")
      );
      this._jobs.splice(indexToRemove - 1, 1);
      prompt("Are you finished deleting jobs? (Y/N) ").toUpperCase() === "N"
        ? (moreJobsToRemove = true)
        : (moreJobsToRemove = false);
    }
    return this._jobs;
  }

  public static async deleteJob(jobs: Job | Job[]): Promise<void> {
    if (jobs instanceof Job) {
      jobs = [jobs];
    }
    for (let i = 0; i < jobs.length; i++) {
      const job: Job = jobs[i];
      fs.rmSync(job.path);
      const index = JobBuilder._jobs.indexOf(job);
      JobBuilder._jobs.splice(index, 1);
      JobBuilder._filenames.splice(index, 1);
      Config.pickups.map((pickup) => {
        if (pickup.jobs.includes(job)) {
          pickup.jobs.splice(pickup.jobs.indexOf(job), 1);
        }
      });
    }
  }

  // TODO: pass jobs into Map class and do order from there. should return jobs or get jobs from address
  // TODO: not do Maps.getURL, and to like mapsTo mapsFrom etc
  /**
   * Uses google maps API to either create a path with time signatures or
   * follows user's instruction on the path and adds time signatures.
   *
   * @param optimise Boolean: true => optimise path, false => users path.
   * @returns
   */
  public static async doOrder(optimise?: boolean) {
    const pickups = JobBuilder.getPickups();
    let jobs: Job[] = [];
    if (pickups.length > 0) {
      const url = Map.getURL(Config.office, pickups[0].address, [], false);
      const response = await Map.maps(url);
      if (response.routes) {
        pickups[0].timeToArrive = response.routes[0].legs[0].duration.value;
      }
    }
    if (!optimise) {
      jobs = this._jobs;
      this._path = this._jobs;
      for (let i = 0; i < pickups.length; i++) {
        this.printJobs();
        let jobIndex = Number(
          prompt(
            `Before which number job should ${capitaliseWords(
              pickups[i].shop
            )} pickup be placed? `
          )
        );
        while (jobIndex < 0 || jobIndex > JobBuilder._jobs.length) {
          console.log("invalid");
          jobIndex = Number(
            prompt(
              `Before which number job should ${capitaliseWords(
                pickups[i].shop
              )} pickup be placed? `
            )
          );
        }

        const index = JobBuilder._path.indexOf(jobs[jobIndex]);
        this._path = [
          ...this._path.slice(0, index - 1),
          pickups[i],
          ...this._path.slice(index - 1),
        ];
      }

      const url = Map.getURL(
        Config.office,
        Config.office,
        this._path.map((place) => {
          if (place instanceof Pickup) {
            return place.address;
          } else {
            return place.customerAddress;
          }
        }),
        false
      );
      let response = await Map.maps(url);
      let legs: legsReturn[];
      if (response.routes) {
        legs = response.routes[0].legs;
      } else {
        return;
      }
      for (let i = 0; i < legs.length; i++) {
        if (legs[i].end_address === Config.office) {
          JobBuilder.toHome = legs[i].duration.value;
        }
        this._path.filter((place) => {
          if (
            place instanceof Pickup &&
            place.address === legs[i].end_address
          ) {
            place.timeToArrive = legs[i].duration.value;
          } else if (
            place instanceof Job &&
            place.address === legs[i].end_address
          ) {
            place.timeToArrive = legs[i].duration.value;
          }
        });
      }
    } else {
      for (let i = 0; i < pickups.length; i++) {
        this._path.push(pickups[i]);
        let origin: string = pickups[i].address;
        let destination: string = Config.office;
        let waypoints = pickups[i].jobs.map((job) => job.customerAddress);
        waypoints.push(
          ...pickups
            .filter((pickup) => pickups.indexOf(pickup) > i)
            .map((pickup) => pickup.address)
        );
        waypoints = [...new Set(waypoints)];
        const url = Map.getURL(origin, destination, waypoints, true);
        let response = await Map.maps(url);
        let legs: legsReturn[];
        if (response.routes) {
          legs = response.routes[0].legs;
        } else {
          legs = [];
          return false;
        }
        let past = false;
        for (let j = 0; j < legs.length; j++) {
          if (
            i === pickups.length - 1 &&
            legs[j].end_address === Config.office
          ) {
            JobBuilder.toHome = legs[j].duration.value;
          }
          if (
            i !== pickups.length - 1 &&
            legs[j].end_address === pickups[i + 1].address
          ) {
            past = true;
            pickups[i + 1].timeToArrive = legs[j].duration.value;
          }
          if (!past) {
            const jobsFound = pickups[i].jobs.filter(
              (job) => job.address === legs[j].end_address
            );
            jobsFound.forEach(
              (job) => (job.timeToArrive = legs[j].duration.value)
            );
            jobs.push(...jobsFound);
            this._path.push(...jobsFound);
          } else {
            pickups[i + 1].jobs.push(
              ...pickups[i].jobs.filter(
                (job) => job.address === legs[j].end_address
              )
            );
          }
        }
      }
    }
    if (jobs.length + pickups.length !== this._path.length) {
      console.error("Jobs:");
      console.error(jobs);
      console.error("Pickups:");
      console.error(pickups);
      console.error("Path:");
      console.error(this._path);
      throw new Error("Job/Pickup missed.");
    }
    if (this.originalJobs.length - this.combinedJobsCount != jobs.length) {
      console.error("Error could be one of these:");
      console.error(
        this.originalJobs
          .filter((job) => !jobs.includes(job))
          .map((job) => job.fileName)
      );
      throw new Error(
        `Error: should be ${
          this.combinedJobsCount + this.originalJobs.length
        } jobs, received ${jobs.length}`
      );
    }
    JobBuilder._jobs = jobs;
  }

  // TODO: read runsheet in toFix folder and order accordingly

  /**
   * Reads already created Runsheet and relates each job to a jobsheet.
   * Remembers the order from this runsheet and orders the Jobs as such.
   *
   * @returns
   */
  public static async fixOrder(): Promise<boolean> {
    let file: string | string[];
    file = fs.readdirSync(this.toFixFolder).filter((f) => f.endsWith(".xlsx"));
    if (file.length === 1) {
      file = file[0];
    } else if (file.length > 1) {
      console.log(file);
      throw new Error("More than one runsheet in toFix folder");
    } else {
      throw new Error("No runsheet in toFix folder");
    }
    const newJobs: Job[] = [];
    const wb = new Workbook();
    await wb.xlsx.readFile(`${this.toFixFolder}/${file}`);
    const ws = wb.getWorksheet(Config.runsheetTemplateSheetName);
    for (let i = 4; ws.getCell(`A${i}`).value; i++) {
      let jobsFilter: Job | Job[];
      jobsFilter = this._jobs.filter((job) => {
        if (job.customerName === String(ws.getCell(`D${i}`).value)) {
          return true;
        }
        return false;
      });
      if (jobsFilter.length === 1) {
        newJobs.push(jobsFilter[0]);
      } else {
        throw new Error("Error reading the runsheet");
      }
    }

    JobBuilder._jobs = newJobs;

    fs.rmSync(`${this.toFixFolder}/${file}`);

    return true;
  }

  /**
   * Follows standard protocol of reading the delivery service and makes an
   * attempt to read incorrectly inputted delivery service.
   *
   * @param deliveryService String: Delivery service box (if wrongly inputted).
   * @param deliveryOnly Boolean: Delivery only box ticked.
   * @param unpack Boolean: Unpack and Connect box ticked.
   * @param premium Boolean: Premium box ticked.
   *
   * @returns
   */
  private static findDeliveryService(
    deliveryService: string,
    deliveryOnly: boolean,
    unpack: boolean,
    premium: boolean
  ): string {
    if (deliveryService !== "NULL" && deliveryService.length > 0) {
      const ret = findReturn(deliveryService);
      if (ret) {
        return ret;
      }
      const xTick: boolean = deliveryService.includes("X");
      const xTickArray: string[] = deliveryService.split("[");
      let checkedOption = "";
      xTickArray.shift();
      xTickArray.forEach((option) => {
        if (option.includes("X")) {
          checkedOption = option;
        }
      });
      if (
        (xTick && checkedOption.includes("PREMIUM")) ||
        (!xTick && deliveryService.includes("PREMIUM"))
      ) {
        return "Premium";
      } else if (
        (xTick && checkedOption.includes("UNPACK")) ||
        (!xTick && deliveryService.includes("UNPACK"))
      ) {
        return "Unpack Connect";
      } else if (
        (xTick && checkedOption.includes("DELIVERY")) ||
        (!xTick && deliveryService.includes("DELIVERY"))
      ) {
        return "Delivery Only";
      }
      return "Delivery Only";
    }

    if (deliveryOnly) {
      return "Delivery Only";
    } else if (unpack) {
      return "Unpack Connect";
    } else if (premium) {
      return "Premium";
    }
    return "Delivery Only";
  }

  /**
   * @returns Static Jobs array.
   */
  static get jobs(): Job[] {
    return this._jobs;
  }

  /**
   * @returns Transit path.
   */
  static get path(): Array<Job | Pickup> {
    return this._path;
  }

  /**
   * Prints Jobs to console.
   * n. Name - Suburb - Pickup
   */
  private static printJobs(): void {
    const jobs = this._jobs;
    for (let job in jobs) {
      console.log(
        `${Number(job) + 1}. ${jobs[job].customerName} - ${
          jobs[job].suburb
        } - ${jobs[job].pickup}`
      );
    }
  }

  // Returns the addresses of the pickups that are in use.
  private static getPickups(): Pickup[] {
    return Config.pickups.filter((pickup) => pickup.jobs.length);
  }
}
