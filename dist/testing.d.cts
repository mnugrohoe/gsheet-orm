import { D as Driver, c as DateFormat, d as ColumnSpec, e as RawRow, f as Cell, g as RowUpdate } from './types-BK6pNUW2.cjs';

/**
 * In-memory driver for unit-testing code that uses gsheet-orm without touching Google.
 *
 *   const User = db.model("users", schema, { driver: new MemoryDriver() });
 */
declare class MemoryDriver implements Driver {
    readonly kind: "table" | "sheet";
    readonly dateFormat: DateFormat;
    header: string[];
    rows: unknown[][];
    constructor(opts?: {
        kind?: "table" | "sheet";
        header?: string[];
        rows?: unknown[][];
    });
    currentHeader(): Promise<string[] | null>;
    init(columns: ColumnSpec[], { migrate }: {
        migrate: boolean;
    }): Promise<string[]>;
    /** Moves columns and their cells, like a column move in Sheets. */
    arrange(order: string[]): Promise<string[]>;
    read(): Promise<RawRow[]>;
    append(rows: Cell[][]): Promise<void>;
    /** Writes only the defined cells, like the real drivers. */
    update(rows: RowUpdate[]): Promise<void>;
    remove(rowNums: number[]): Promise<void>;
}

export { MemoryDriver };
