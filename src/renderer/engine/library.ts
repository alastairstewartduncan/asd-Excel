// The complete function library: loading this file registers every worksheet function.
import { CATEGORIES, FUNCTIONS, HELP } from "./functions";
import "./functions-array";
import "./functions-more";
import { liftScalars } from "./lift";

liftScalars();

export { CATEGORIES, FUNCTIONS, HELP };

/** Every function name, sorted, for autocomplete. */
export const FUNCTION_NAMES = Object.keys(FUNCTIONS).sort();
