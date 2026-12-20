/**
 * The cache of the running script (also kept in the script cache): headers, folder ids, file ids and sheet ids.
 */
export type GlobalCache = Record<string, Record<string, any>>
