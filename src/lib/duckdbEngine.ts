import * as duckdb from '@duckdb/duckdb-wasm';
import duckdbMvpWasm from '@duckdb/duckdb-wasm/dist/duckdb-mvp.wasm?url';
import duckdbMvpWorker from '@duckdb/duckdb-wasm/dist/duckdb-browser-mvp.worker.js?url';
import duckdbEhWasm from '@duckdb/duckdb-wasm/dist/duckdb-eh.wasm?url';
import duckdbEhWorker from '@duckdb/duckdb-wasm/dist/duckdb-browser-eh.worker.js?url';
import { tableFromIPC, type Table } from 'apache-arrow';

export interface DuckDbQueryResult {
  columns: string[];
  rows: Array<Record<string, unknown>>;
  elapsedMs: number;
  engine: 'duckdb-wasm' | 'arrow-columnar-fallback';
}

class BrowserDuckDbEngine {
  private db: duckdb.AsyncDuckDB | null = null;
  private conn: duckdb.AsyncDuckDBConnection | null = null;
  private initPromise: Promise<void> | null = null;
  private arrowFallbackTable: Table | null = null;
  private mode: 'duckdb-wasm' | 'arrow-columnar-fallback' = 'duckdb-wasm';
  private loadedRows = 0;

  async init(): Promise<{ mode: 'duckdb-wasm' | 'arrow-columnar-fallback' }> {
    if (this.initPromise) {
      await this.initPromise;
      return { mode: this.mode };
    }

    this.initPromise = (async () => {
      try {
        const MANUAL_BUNDLES: duckdb.DuckDBBundles = {
          mvp: {
            mainModule: duckdbMvpWasm,
            mainWorker: duckdbMvpWorker,
          },
          eh: {
            mainModule: duckdbEhWasm,
            mainWorker: duckdbEhWorker,
          },
        };

        const bundle = await duckdb.selectBundle(MANUAL_BUNDLES);
        if (!bundle.mainWorker) {
          throw new Error('DuckDB worker bundle unavailable');
        }
        const worker = new Worker(bundle.mainWorker);
        const logger = new duckdb.VoidLogger();
        const db = new duckdb.AsyncDuckDB(logger, worker);
        await db.instantiate(bundle.mainModule, bundle.pthreadWorker);
        const conn = await db.connect();

        this.db = db;
        this.conn = conn;
        this.mode = 'duckdb-wasm';
      } catch (err) {
        console.warn('DuckDB-WASM fallback to Arrow columnar execution:', err);
        this.mode = 'arrow-columnar-fallback';
      }
    })();

    await this.initPromise;
    return { mode: this.mode };
  }

  async loadArrowIpcStream(ipcBytes: Uint8Array, tableName = 'fact_analytics'): Promise<{ rowsLoaded: number; mode: string; elapsedMs: number }> {
    const t0 = performance.now();
    await this.init();

    const arrowTable = tableFromIPC(ipcBytes);
    this.arrowFallbackTable = arrowTable;
    this.loadedRows = arrowTable.numRows;

    if (this.mode === 'duckdb-wasm' && this.conn) {
      try {
        await this.conn.query(`DROP TABLE IF EXISTS ${tableName}`);
        await this.conn.insertArrowFromIPCStream(ipcBytes, { name: tableName, create: true });
      } catch (err) {
        console.warn('DuckDB Arrow insert failed, falling back to Arrow columnar vector scan:', err);
        this.mode = 'arrow-columnar-fallback';
      }
    }

    return {
      rowsLoaded: this.loadedRows,
      mode: this.mode,
      elapsedMs: Number((performance.now() - t0).toFixed(2)),
    };
  }

  async runSql(sql: string): Promise<DuckDbQueryResult> {
    const t0 = performance.now();
    await this.init();

    if (this.mode === 'duckdb-wasm' && this.conn) {
      const result = await this.conn.query(sql);
      const columns = result.schema.fields.map((f) => f.name);
      const rows = result.toArray().map((rowProxy) => {
        const obj: Record<string, unknown> = {};
        for (const col of columns) {
          const val = rowProxy[col];
          obj[col] = typeof val === 'bigint' ? Number(val) : val;
        }
        return obj;
      });
      return {
        columns,
        rows,
        elapsedMs: Number((performance.now() - t0).toFixed(2)),
        engine: 'duckdb-wasm',
      };
    }

    // Columnar Arrow vector fallback aggregation
    if (!this.arrowFallbackTable) {
      return { columns: [], rows: [], elapsedMs: 0, engine: 'arrow-columnar-fallback' };
    }

    const table = this.arrowFallbackTable;
    const cityCol = table.getChild('City');
    const lossCol = table.getChild('Loss Value');
    const recCol = table.getChild('Recovery Value');
    const agg = new Map<string, { City: string; Records: number; Total_Loss: number; Total_Recovery: number }>();

    for (let i = 0; i < table.numRows; i++) {
      const city = String(cityCol?.get(i) ?? 'Unknown');
      const loss = Number(lossCol?.get(i) ?? 0);
      const rec = Number(recCol?.get(i) ?? 0);
      const cur = agg.get(city) || { City: city, Records: 0, Total_Loss: 0, Total_Recovery: 0 };
      cur.Records += 1;
      cur.Total_Loss += loss;
      cur.Total_Recovery += rec;
      agg.set(city, cur);
    }

    const rows = Array.from(agg.values()).sort((a, b) => b.Total_Loss - a.Total_Loss);
    return {
      columns: ['City', 'Records', 'Total_Loss', 'Total_Recovery'],
      rows,
      elapsedMs: Number((performance.now() - t0).toFixed(2)),
      engine: 'arrow-columnar-fallback',
    };
  }

  async clearTable(tableName = 'fact_analytics'): Promise<void> {
    this.arrowFallbackTable = null;
    this.loadedRows = 0;
    if (this.mode === 'duckdb-wasm' && this.conn) {
      try {
        await this.conn.query(`DROP TABLE IF EXISTS ${tableName}`);
      } catch {
        // ignore if table didn't exist
      }
    }
  }

  getStatus() {
    return {
      mode: this.mode,
      loadedRows: this.loadedRows,
    };
  }
}

export const duckDbEngine = new BrowserDuckDbEngine();
