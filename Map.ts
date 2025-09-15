import axios from "axios";
import Config from "./Config";

export interface legsReturn {
  start_address: string;
  end_address: string;
  duration: {
    text: string;
    value: number;
  };
}

interface routesReturn {
  legs: legsReturn[];
}

interface mapsReturn {
  status: string;
  routes?: routesReturn[];
}

export default class Map {
  public static async checkAddress(
    address: string
  ): Promise<{ success: boolean; address?: string }> {
    const data = await Map.maps(Map.getURL(Config.office, address, [], false));
    if (data.status === "OK" && data.routes) {
      return {
        success: true,
        address: data.routes[0].legs[0].end_address,
      };
    }
    return {
      success: false,
    };
  }
  public static getURL(
    origin: string,
    destination: string,
    waypoints: string[],
    optimise: boolean
  ): string {
    return `https://maps.googleapis.com/maps/api/directions/json?origin=${origin}&destination=${destination}&waypoints=optimize:${optimise}|${waypoints.join(
      "|"
    )}&optimize=${optimise ? "time" : "false"}&key=${process.env.API_KEY}`;
  }
  public static async maps(url: string): Promise<mapsReturn> {
    // console.log("Making API request");
    const response = await axios.get(url);
    return response.data;
  }
}
