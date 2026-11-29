import { runTaskWalkthrough } from "../src/recipes/walkthrough.js";
const args=process.argv.slice(2);
if(args.length!==2||args[0]!=="--out"||!args[1]?.trim())throw new Error("Usage: pnpm demo:tasks --out <new-output-directory>");
const result=await runTaskWalkthrough(args[1]);
console.log(JSON.stringify(result,null,2));
