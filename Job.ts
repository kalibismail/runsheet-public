import Area from "./Area";
import Config from "./Config";
import Product from "./Product";
import {
  capitaliseWords,
  findReturn,
  shrinkStore,
  trimJB,
  isJB,
} from "./Helpers";
import Map from "./Map";
import JobBuilder from "./JobBuilder";
import Place from "./Place";

export default class Job implements Place {
  private _filename: string = String();
  private _path: string = String();
  private _reference: string = String();
  private _storeOfSale: string = String();
  private _pickupAddress: string = String();
  private _suburb: string = String();
  private _zone: string = String();
  private _deliveryAddress: string = String();
  private _customerAddress: string = String();
  public _mapsAddress: string = String();
  private _customerName: string = String();
  private _phoneNumber: string = String();
  private _secPhoneNumber: string = String();
  private _specialInstructions: string = String();
  private _deliveryService: string = String();
  private _products: Product[] = [];
  // Do maps first and decide how im going to store eta (probably Date)
  public timeToArrive: number = 0;
  public timeSpent: number = 0;
  public eta: Date = new Date();

  public constructor(
    filename: string,
    reference: string,
    storeOfSale: string,
    pickupAddress: string,
    deliveryAddress: string,
    customerName: string,
    phoneNumber: string,
    secPhoneNumber: string,
    specialInstructions: string,
    deliveryService: string,
    products: Product[]
  ) {
    this.buildFilename(filename);
    this.buildReference(reference);
    this.buildCustomerName(customerName.toUpperCase());
    this.buildStoreOfSale(storeOfSale.toUpperCase());
    this.buildDeliveryService(deliveryService.toUpperCase());
    this.buildPickupAddress(pickupAddress.toUpperCase());
    this.buildDeliveryAddress(deliveryAddress.toUpperCase());
    this.buildCustomerAddress();
    this.buildPhoneNumber(phoneNumber);
    this.buildSecPhoneNumber(secPhoneNumber);
    this.buildSpecialInstructions(specialInstructions.toUpperCase());
    this.buildProducts(products);
    this.buildSuburb();
    this.buildTimeSpent();
  }

  private buildFilename(filename: string): void {
    this._filename = filename.split("/").slice(-1)[0];
    this._path = filename;
  }

  private buildReference(reference: string): void {
    this._reference = reference;
  }

  private buildStoreOfSale(storeOfSale: string): void {
    this._storeOfSale = trimJB(storeOfSale);
  }

  // have to do return to ___ if delivery address is customer address
  private buildPickupAddress(pickupAddress: string): void {
    if (pickupAddress.length === 0) {
      const errStr = `${this.customerName} has no pickup address.`;
      throw new Error(errStr);
    }
    const pickup = Config.pickups.filter((pickup) =>
      pickupAddress.includes(pickup.short)
    );
    if (!isJB(pickupAddress)) {
      this._customerAddress = pickupAddress;
      Config.pickups[0].jobs.push(this);
    } else {
      pickup[pickup.length - 1].jobs.push(this);
    }
    this._pickupAddress = pickupAddress;
  }

  private buildDeliveryAddress(deliveryAddress: string): void {
    if (deliveryAddress.length === 0) {
      const errStr = `${this.customerName} has no delivery address.`;
      throw new Error(errStr);
    }
    if (!isJB(deliveryAddress)) {
      this._customerAddress = deliveryAddress;
    }
    this._deliveryAddress = deliveryAddress;
  }

  private buildCustomerAddress(): void {
    // delivery and pickup address is just the shop
    if (isJB(this._deliveryAddress) && isJB(this._pickupAddress)) {
      // transfers
      this._customerAddress = Config.pickups.filter((pickup) =>
        this._deliveryAddress.includes(pickup.short)
      )[0].address;
    }
    if (!this._customerAddress) {
      const errStr = `${this._filename}: cannot find address for ${this._customerName}`;
      throw new Error(errStr);
    }
  }

  public buildSuburb() {
    // maybe do this with map address??
    const area = this.getArea(this._customerAddress.toUpperCase());
    this._suburb = area.suburb;
    this._zone = area.zone;
    if (area.status) {
      this._customerAddress === this._deliveryAddress
        ? (this._deliveryAddress += ` ${this.suburb}`)
        : (this._pickupAddress += ` ${this.suburb}`);
      this._customerAddress += ` ${this.suburb}`;
      console.log(this._customerAddress);
    }
  }

  private buildCustomerName(customerName: string): void {
    if (customerName.length === 0) {
      console.log(`${this._filename} has no customer name.`);
    }
    this._customerName = customerName.trim();
  }

  private buildPhoneNumber(phoneNumber: string): void {
    this._phoneNumber = phoneNumber;
  }

  private buildSecPhoneNumber(secPhoneNumber: string): void {
    this._secPhoneNumber = secPhoneNumber;
  }

  private buildSpecialInstructions(specialInstructions: string): void {
    this._specialInstructions = specialInstructions;
  }

  private buildDeliveryService(deliveryService: string): void {
    this._deliveryService = deliveryService;
  }

  private buildProducts(products: Product[]): void {
    this._products = products;
    if (!isJB(this._pickupAddress)) {
      return;
    }
    for (let product of products) {
      JobBuilder.totalItems += product.qty;
      Config.pickups.filter((pickup) =>
        this._pickupAddress.includes(pickup.short)
      )[0].count += product.qty;
    }
  }

  public async buildMapsAddress() {
    const response = await Map.checkAddress(this.customerAddress);
    if (response.success && response.address) {
      this._mapsAddress = response.address;
    } else {
      const errStr = `Address issue with ${this.customerName}`;
      throw new Error(errStr);
    }
  }

  private buildTimeSpent() {
    if (this._deliveryService === "DELIVERY ONLY") {
      this.timeSpent =
        (Config.DELIVERY_ONLY_TIME + 2 * (this.itemCount - 1)) * 60;
    } else if (this._deliveryService.includes("UNPACK")) {
      this.timeSpent = (Config.UNPACK_TIME + 2 * (this.itemCount - 1)) * 60;
    } else {
      this.timeSpent = (Config.PREMIUM_TIME + 2 * (this.itemCount - 1)) * 60;
    }
  }

  private getArea(address: string): Area {
    return new Area(address);
  }

  get fileName(): string {
    return this._filename;
  }

  get path(): string {
    return this._path;
  }

  get reference(): string {
    return this._reference;
  }

  get storeOfSale(): string {
    return trimJB(this._storeOfSale);
  }

  get pickupAddress(): string {
    return this._pickupAddress;
  }

  get pickup(): string {
    if (
      Config.pickups.filter(
        (pickup) => pickup.address === this._customerAddress
      ).length > 0
    ) {
      return shrinkStore(this._pickupAddress);
    } else if (this._customerAddress !== this._deliveryAddress) {
      return this.suburb;
    }
    for (let pickupOne of Config.pickups) {
      for (let pickupTwo of Config.pickups) {
        if (pickupOne === pickupTwo) {
          continue;
        } else if (
          this._pickupAddress.includes(pickupOne.short) &&
          this._pickupAddress.includes(pickupTwo.short)
        ) {
          return pickupOne.short[0] + "/" + pickupTwo.short[0];
        }
      }
    }
    return shrinkStore(this._pickupAddress);
  }

  get suburb(): string {
    return capitaliseWords(this._suburb);
  }

  get zone(): number {
    return Number(this._zone);
  }

  get deliveryAddress(): string {
    return this._deliveryAddress;
  }

  get customerAddress(): string {
    return this._customerAddress;
  }

  get address(): string {
    return this._mapsAddress;
  }

  get customerName(): string {
    return capitaliseWords(this._customerName);
  }

  get phoneNumber(): string {
    return this._phoneNumber;
  }

  get secPhoneNumber(): string {
    return this._secPhoneNumber;
  }

  get specialInstructions(): string {
    return capitaliseWords(this._specialInstructions);
  }

  get deliveryService(): string {
    if (this._customerAddress !== this._deliveryAddress) {
      // returns with no pickup
      this._deliveryService = `Return to ${capitaliseWords(
        shrinkStore(this._deliveryAddress)
      )}`;
    }

    const ret = findReturn(this._specialInstructions);
    return ret ? ret : capitaliseWords(this._deliveryService);
  }

  get products(): Product[] {
    return this._products;
  }

  get itemCount(): number {
    return this._products.reduce((total, product) => total + product.qty, 0);
  }

  get tvs(): string {
    const tvs = this._products.filter((product) => product.type === "TV");
    if (tvs.length === 0) {
      return String();
    } else if (tvs.length === 1) {
      return capitaliseWords(tvs[0].description);
    }
    let ret = tvs.reduce(
      (accumulator, tv) => accumulator + tv.description + ", ",
      ""
    );
    return capitaliseWords(ret.slice(0, -2));
  }

  get whitegoods(): string {
    const whitegoods = this._products.filter(
      (product) => product.type === "WHITEGOOD"
    );
    if (whitegoods.length === 0) {
      return String();
    } else if (whitegoods.length === 1) {
      return capitaliseWords(whitegoods[0].description);
    }
    let ret = whitegoods.reduce(
      (accumulator, tv) => accumulator + tv.description + ", ",
      ""
    );
    return capitaliseWords(ret.slice(0, -2));
  }

  get xman(): string {
    if (this.products.filter((product) => product.weight > 90).length) {
      return "xman";
    }
    return String();
  }
}
