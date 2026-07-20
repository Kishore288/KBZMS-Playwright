// Minimal ambient type declarations for xlsx-populate.
// This package ships no .d.ts of its own and there is no @types/xlsx-populate
// package on npm, so we hand-declare just the API surface this project uses.
// If you start using more of xlsx-populate's API elsewhere, extend this file
// rather than switching back to `any`.

declare module 'xlsx-populate' {
    namespace XlsxPopulate {
        interface Cell {
            /** Gets the cell's current value. */
            value(): any;
            /** Sets the cell's value and returns the Cell for chaining. */
            value(value: any): Cell;
        }

        interface Sheet {
            /** Gets a cell by A1-style address, e.g. sheet.cell('AC23'). */
            cell(address: string): Cell;
        }

        interface Workbook {
            /** Gets a sheet by name. Returns undefined if it doesn't exist. */
            sheet(sheetName: string): Sheet | undefined;
            /** Saves the workbook back to the given file path. */
            toFileAsync(path: string): Promise<void>;
        }

        /** Loads a workbook from an existing .xlsx file on disk. */
        function fromFileAsync(path: string): Promise<Workbook>;
    }

    export = XlsxPopulate;
}