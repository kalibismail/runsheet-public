export default class Product {
  private _model: string = String();
  private _sku: string = String();
  public _description: string = String();
  private _qty: number = 0;
  private _weight: number = 0;
  private _length: number = 0;
  private _height: number = 0;
  private _width: number = 0;
  private _type: "TV" | "WHITEGOOD" = "WHITEGOOD";

  constructor(
    model: string,
    sku: string,
    description: string,
    qty: number,
    weight: number,
    length: number,
    height: number,
    width: number
  ) {
    this._model = model;
    this._sku = sku;
    this._description = description;
    this._qty = qty;
    this._weight = weight;
    this._length = length;
    this._height = height;
    this._width = width;
    this.separateItems();
  }

  private separateItems(): void {
    const desc = this._description.toUpperCase();
    if (desc.includes("TV") || desc.includes('"') || desc.includes("INCH")) {
      this._type = "TV";
    } else if (
      desc.includes("FRIDGE") ||
      desc.includes("FRONT") ||
      desc.includes("TOP") ||
      desc.includes("WASH") ||
      desc.includes("CHAIR") ||
      desc.includes("DRY") ||
      desc.includes("SOUND") ||
      desc.includes("SCREEN") ||
      desc.includes("MOUNT") ||
      desc.includes("BRACKET") ||
      desc.includes("FREEZER") ||
      desc.includes("AIR")
    ) {
      this._type = "WHITEGOOD";
    } else {
      this._type = "TV";
    }
  }

  get model(): string {
    return this._model;
  }

  get sku(): string {
    return this._sku;
  }

  get description(): string {
    return this._description;
  }

  get qty(): number {
    return this._qty;
  }

  get weight(): number {
    return this._weight;
  }

  get length(): number {
    return this._length;
  }

  get height(): number {
    return this._height;
  }

  get width(): number {
    return this._width;
  }

  get type(): string {
    return this._type;
  }
}
