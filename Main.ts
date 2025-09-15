// ISSUE IF RETURNING TO MULTIPLE ADDRESS OR IF
import { configDotenv } from "dotenv";
import { start } from "./Helpers";
configDotenv({ quiet: true });
async function main(opt?: string) {
  start(opt);
}

main(process.argv[2]);
