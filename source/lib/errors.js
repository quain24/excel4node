/**
 * Error returned (never thrown) by Workbook.write() and Workbook.writeToBuffer().
 * @property {String} code E4N_GENERATE (workbook could not be built), E4N_WRITE (file could not be written)
 * or E4N_HANDLER (unsupported handler passed to write())
 * @property {String} fileName File name given to write(), when known
 * @property {Error} cause The original error, when there is one
 */
class WorkbookError extends Error {
    constructor(message, { code, fileName, cause } = {}) {
        super(message, cause === undefined ? undefined : { cause });
        this.name = 'WorkbookError';
        this.code = code;
        if (fileName !== undefined) {
            this.fileName = fileName;
        }
    }
}

module.exports = WorkbookError;
