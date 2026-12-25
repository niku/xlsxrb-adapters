# Benchmark Results: xlsxrb-adapters vs. caxlsx, rubyXL, roo, xsv, creek, write_xlsx & xlsxrb

This document provides dedicated benchmarks comparing migration paths from peer XLSX libraries to `xlsxrb`:
1. **Caxlsx Migration**: Comparing `caxlsx` (4.5.0), `xlsxrb-adapters (Caxlsx)` (both In-Memory and Streaming), and native `xlsxrb`.
2. **RubyXL Migration**: Comparing `rubyXL` (3.5.0), `xlsxrb-adapters (RubyXL)`, and native `xlsxrb`.
3. **Roo Migration**: Comparing `roo` (4.0.0), `xlsxrb-adapters (Roo)`, and native `xlsxrb`.
4. **Xsv Migration**: Comparing `xsv` (1.4.1), `xlsxrb-adapters (Xsv)`, and native `xlsxrb`.
5. **Creek Migration**: Comparing `creek` (2.6.3), `xlsxrb-adapters (Creek)`, and native `xlsxrb`.
6. **WriteXLSX Migration**: Comparing `write_xlsx` (1.15.7), `xlsxrb-adapters (WriteXLSX)`, and native `xlsxrb`.

## Methodology

The benchmark suite follows the isolated subprocess approach established in [`xlsxrb`](https://github.com/niku/xlsxrb):
- **Environment**: `xlsxrb 0.3.0`, `xlsxrb-adapters 0.3.0`, `ruby 4.0.5 (2026-05-20 revision 64336ffd0e) +PRISM [aarch64-linux]`.
- **Process Isolation**: Each library run executes in a dedicated subprocess with initial GC compaction to eliminate cross-library memory pollution and retain pure execution measurements.
- **Time Measurement**: Monotonic clock via `Process.clock_gettime(Process::CLOCK_MONOTONIC)`.
- **Peak Memory**: Linux kernel High Water Mark (`VmHWM`) via `/proc/self/status`, tracking maximum physical memory consumption.
- **GC Overhead**: Tracking garbage collection cycles with `GC.stat[:count]`.
- **Statistical Aggregation**: 3 isolated runs per benchmark, reporting Median and Mean.

---

## 1. Caxlsx Migration Benchmarks (caxlsx vs. xlsxrb-adapters vs. xlsxrb)

*Note: Official `caxlsx` is a write-only library designed for building and exporting spreadsheets. Accordingly, benchmarks evaluate generation and serialization throughput and memory efficiency. To read XLSX files, use `xlsxrb` directly (`Xlsxrb.read` / `Xlsxrb.stream`).*

### 1.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Write Performance (Generation & Export)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. caxlsx Speed |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`caxlsx` (4.5.0)** | Native Generative Tree | 5.181 s | 170.9 MB | 20.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Caxlsx)`** | **Caxlsx API + xlsxrb core** | **8.411 s** | **495.7 MB** | **35.0** | 0.6x (builder DOM) |
| **`xlsxrb-adapters (Caxlsx Streaming)`** | **Caxlsx DSL + Streaming Writer** | **0.713 s** | **92.2 MB** | **10.0** | **~7.3x faster** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 2.964 s | 394.8 MB | 11.0 | ~1.7x faster |
| `xlsxrb (Streaming)` | Native Streaming Writer | 0.666 s | 85.4 MB | 9.0 | ~7.8x faster |

---

### 1.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. caxlsx Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`caxlsx` (Original 4.5.0)** | 0.538 s | 48.3 MB | 7.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Caxlsx)`** | **0.798 s** | **105.3 MB** | **13.0** | 0.7x (builder DOM) |
| **`xlsxrb-adapters (Caxlsx Streaming)`** | **0.068 s** | **69.7 MB** | **0.0** | **~7.9x faster** |
| `xlsxrb (In-Memory)` | 0.268 s | 91.7 MB | 2.0 | ~2.0x faster |
| `xlsxrb (Streaming)` | 0.069 s | 63.4 MB | 0.0 | ~7.8x faster |

---

### 1.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. caxlsx Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`caxlsx` (Original 4.5.0)** | 0.074 s | 36.8 MB | 0.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Caxlsx)`** | **0.084 s** | **70.9 MB** | **1.0** | 0.9x (builder DOM) |
| **`xlsxrb-adapters (Caxlsx Streaming)`** | **0.011 s** | **63.2 MB** | **0.0** | **~6.7x faster** |
| `xlsxrb (In-Memory)` | 0.030 s | 59.4 MB | 0.0 | ~2.5x faster |
| `xlsxrb (Streaming)` | 0.011 s | 58.5 MB | 0.0 | ~6.7x faster |

---

## 2. RubyXL Migration Benchmarks (rubyXL vs. xlsxrb-adapters vs. xlsxrb)

### 2.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Write Performance (Generation & Export)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. rubyXL Speed | vs. rubyXL Memory |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (3.5.0)** | Native In-Memory DOM | 33.566 s | 2,382.6 MB | 72.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **RubyXL API + xlsxrb core** | **6.548 s** | **614.8 MB** | **20.0** | **~5.1x faster** | **74.2% reduced** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 2.964 s | 394.8 MB | 11.0 | ~11.3x faster | 83.4% reduced |
| `xlsxrb (Streaming)` | Native Streaming Writer | 0.666 s | 85.4 MB | 9.0 | ~50.4x faster | 96.4% reduced |

#### Read Performance (Parsing & Cell Iteration)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. rubyXL Speed | vs. rubyXL Memory |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (3.5.0)** | Native In-Memory DOM | 27.548 s | 2,267.2 MB | 121.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **RubyXL API + xlsxrb core** | **7.068 s** | **689.4 MB** | **28.0** | **~3.9x faster** | **69.6% reduced** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 4.235 s | 449.2 MB | 22.0 | ~6.5x faster | 80.2% reduced |
| `xlsxrb (Streaming)` | Native Streaming Reader | 2.341 s | 117.1 MB | 30.0 | ~11.8x faster | 94.8% reduced |

---

### 2.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. rubyXL Speed | vs. rubyXL Memory |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (Original 3.5.0)** | 2.297 s | 276.9 MB | 29.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **0.624 s** | **113.4 MB** | **11.0** | **~3.7x faster** | **59.0% reduced** |
| `xlsxrb (In-Memory)` | 0.268 s | 91.7 MB | 2.0 | ~8.6x faster | 66.9% reduced |
| `xlsxrb (Streaming)` | 0.069 s | 63.4 MB | 0.0 | ~33.3x faster | 77.1% reduced |

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. rubyXL Speed | vs. rubyXL Memory |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (Original 3.5.0)** | 2.108 s | 279.7 MB | 43.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **0.673 s** | **125.2 MB** | **10.0** | **~3.1x faster** | **55.2% reduced** |
| `xlsxrb (In-Memory)` | 0.398 s | 116.3 MB | 6.0 | ~5.3x faster | 58.4% reduced |
| `xlsxrb (Streaming)` | 0.239 s | 84.5 MB | 5.0 | ~8.8x faster | 69.8% reduced |

---

### 2.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. rubyXL Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (Original 3.5.0)** | 0.195 s | 60.6 MB | 10.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **0.063 s** | **69.8 MB** | **1.0** | **~3.1x faster** |
| `xlsxrb (In-Memory)` | 0.030 s | 59.4 MB | 0.0 | ~6.5x faster |
| `xlsxrb (Streaming)` | 0.011 s | 58.5 MB | 0.0 | ~17.7x faster |

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. rubyXL Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (Original 3.5.0)** | 0.171 s | 59.4 MB | 12.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **0.064 s** | **69.3 MB** | **1.0** | **~2.7x faster** |
| `xlsxrb (In-Memory)` | 0.039 s | 67.5 MB | 0.0 | ~4.4x faster |
| `xlsxrb (Streaming)` | 0.026 s | 65.2 MB | 0.0 | ~6.6x faster |

---

## 3. Roo Migration Benchmarks (roo vs. xlsxrb-adapters vs. xlsxrb)

*Note: Official `roo` is an extraction and parsing library (read-only for XLSX). Accordingly, benchmarks evaluate file loading and row/cell streaming read throughput and memory footprint.*

### 3.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Read Performance (Parsing & Cell Iteration)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. roo Speed | vs. roo Memory |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`roo` (4.0.0)** | Official Roo Engine | 9.459 s | 147.0 MB | 96.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (Roo)`** | **Roo API + xlsxrb core** | **7.302 s** | **499.1 MB** | **72.0** | **~1.3x faster** | +239.5% (in-memory DOM) |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 4.235 s | 449.2 MB | 22.0 | ~2.2x faster | +205.6% |
| `xlsxrb (Streaming)` | Native Streaming Reader | 2.341 s | 117.1 MB | 30.0 | **~4.0x faster** | **20.3% reduced** |

---

### 3.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. roo Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`roo` (Original 4.0.0)** | 0.796 s | 59.8 MB | 29.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Roo)`** | **0.604 s** | **100.7 MB** | **24.0** | **~1.3x faster** |
| `xlsxrb (In-Memory)` | 0.398 s | 116.3 MB | 6.0 | ~2.0x faster |
| `xlsxrb (Streaming)` | 0.239 s | 84.5 MB | 5.0 | ~3.3x faster |

---

### 3.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. roo Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`roo` (Original 4.0.0)** | 0.082 s | 50.8 MB | 2.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Roo)`** | **0.051 s** | **65.0 MB** | **2.0** | **~1.6x faster** |
| `xlsxrb (In-Memory)` | 0.039 s | 67.5 MB | 0.0 | ~2.1x faster |
| `xlsxrb (Streaming)` | 0.026 s | 65.2 MB | 0.0 | ~3.2x faster |

---

## 4. Xsv Migration Benchmarks (xsv vs. xlsxrb-adapters vs. xlsxrb)

*Note: `xsv` is a fast, lightweight read-only XLSX streaming parser designed for extracting data from tabular worksheets. Benchmarks evaluate reading and cell value extraction.*

### 4.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Read Performance (Parsing & Cell Value Extraction)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. xsv Speed | vs. xsv GC Count |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`xsv` (1.4.1)** | Native C/Ruby Chunk Parser | 14.762 s | 74.7 MB | 1,179.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (Xsv)`** | **Xsv API + xlsxrb core** | **4.743 s** | **176.5 MB** | **94.0** | **~3.1x faster** | **92.0% reduced** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 4.235 s | 449.2 MB | 22.0 | ~3.5x faster | 98.1% reduced |
| `xlsxrb (Streaming)` | Native Streaming Reader | 2.341 s | 117.1 MB | 30.0 | ~6.3x faster | 97.5% reduced |

---

### 4.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. xsv Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`xsv` (Original 1.4.1)** | 1.326 s | 50.1 MB | 244.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Xsv)`** | **0.457 s** | **76.1 MB** | **20.0** | **~2.9x faster** |
| `xlsxrb (In-Memory)` | 0.398 s | 116.3 MB | 6.0 | ~3.3x faster |
| `xlsxrb (Streaming)` | 0.239 s | 84.5 MB | 5.0 | ~5.5x faster |

---

### 4.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. xsv Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`xsv` (Original 1.4.1)** | 0.139 s | 43.0 MB | 12.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Xsv)`** | **0.049 s** | **66.3 MB** | **1.0** | **~2.8x faster** |
| `xlsxrb (In-Memory)` | 0.039 s | 67.5 MB | 0.0 | ~3.6x faster |
| `xlsxrb (Streaming)` | 0.026 s | 65.2 MB | 0.0 | ~5.3x faster |

---

## 5. Creek Migration Benchmarks (creek vs. xlsxrb-adapters vs. xlsxrb)

### 5.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Read Performance

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. creek Speed | vs. creek Memory |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`creek` (2.6.3)** | Upstream Streaming Reader | 7.648 s | 824.4 MB | 414.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (Creek)`** | **Creek API + xlsxrb core** | **4.973 s** | **158.0 MB** | **173.0** | **~1.5x faster** | **80.8% reduced** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 4.235 s | 449.2 MB | 22.0 | ~1.8x faster | 45.5% reduced |
| `xlsxrb (Streaming)` | Native Streaming Reader | 2.341 s | 117.1 MB | 30.0 | ~3.3x faster | **85.8% reduced** |

---

### 5.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. creek Speed | vs. creek Memory |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`creek` (Original 2.6.3)** | 0.714 s | 113.6 MB | 207.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (Creek)`** | **0.478 s** | **76.2 MB** | **34.0** | **~1.5x faster** | **32.9% reduced** |
| `xlsxrb (In-Memory)` | 0.398 s | 116.3 MB | 6.0 | ~1.8x faster | +2.4% |
| `xlsxrb (Streaming)` | 0.239 s | 84.5 MB | 5.0 | ~3.0x faster | 25.6% reduced |

---

### 5.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. creek Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`creek` (Original 2.6.3)** | 0.074 s | 43.9 MB | 10.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Creek)`** | **0.055 s** | **67.2 MB** | **2.0** | **~1.3x faster** |
| `xlsxrb (In-Memory)` | 0.039 s | 67.5 MB | 0.0 | ~1.9x faster |
| `xlsxrb (Streaming)` | 0.026 s | 65.2 MB | 0.0 | ~2.8x faster |

---

## 6. WriteXLSX Migration Benchmarks (write_xlsx vs. xlsxrb-adapters vs. xlsxrb)

*Note: Official `write_xlsx` is a pure Ruby write-only Excel generation library ported from Perl's `Excel::Writer::XLSX`. Accordingly, benchmarks evaluate generation, cell formatting, and serialization throughput and memory efficiency.*

### 6.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Write Performance (Generation & Export)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. write_xlsx Speed |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`write_xlsx` (1.15.7)** | Pure Ruby DOM / Perl Port | 4.771 s | 202.9 MB | 26.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (WriteXLSX)`** | **WriteXLSX API + xlsxrb core** | **4.124 s** | **713.1 MB** | **14.0** | **~1.2x faster (46.2% fewer GCs)** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 2.964 s | 394.8 MB | 11.0 | ~1.6x faster |
| `xlsxrb (Streaming)` | Native Streaming Writer | 0.666 s | 85.4 MB | 9.0 | **~7.2x faster (57.9% lower memory)** |

---

### 6.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. write_xlsx Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`write_xlsx` (Original 1.15.7)** | 0.435 s | 50.5 MB | 10.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (WriteXLSX)`** | **0.375 s** | **121.7 MB** | **4.0** | **~1.2x faster** |
| `xlsxrb (In-Memory)` | 0.268 s | 91.7 MB | 2.0 | ~1.6x faster |
| `xlsxrb (Streaming)` | 0.069 s | 63.4 MB | 0.0 | **~6.3x faster** |

---

### 6.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. write_xlsx Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`write_xlsx` (Original 1.15.7)** | 0.054 s | 32.8 MB | 2.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (WriteXLSX)`** | **0.036 s** | **63.7 MB** | **0.0** | **~1.5x faster** |
| `xlsxrb (In-Memory)` | 0.030 s | 59.4 MB | 0.0 | ~1.8x faster |
| `xlsxrb (Streaming)` | 0.011 s | 58.5 MB | 0.0 | **~4.9x faster** |

---

## 7. Key Takeaways

1. **Caxlsx Migration**:
   - `xlsxrb-adapters (Caxlsx)` provides 100% drop-in API compatibility for existing caxlsx generation code with zero application changes (with higher DOM overhead on large writes: 0.6x–0.9x speed vs `caxlsx` due to `xlsxrb 0.3.0` immutable value objects).
   - `xlsxrb-adapters (Caxlsx Streaming)` offers **~6.7x–7.9x faster writes** with **46.1% lower peak memory** at 1,000,000 cells (`0.713 s`, `92.2 MB`), enabling massive report generation without RAM exhaustion.
2. **RubyXL Migration**:
   - `xlsxrb-adapters (RubyXL)` executes **~3.9x–5.1x faster** on 1,000,000 cells while reducing RAM consumption by **~70–74%** (`614.8 MB` vs. `2,382.6 MB` on write; `689.4 MB` vs. `2,267.2 MB` on read).
   - Full 100% compatibility with official `rubyXL` `3.5.0` RSpec suite (366/366) without any code changes in user applications.
3. **Roo Migration**:
   - `xlsxrb-adapters (Roo)` provides 100% drop-in API compatibility with official `roo` `4.0.0` (including `Roo::Excelx.new`, `Roo::Spreadsheet.open`, `cell`, and `each_row_streaming`) while running **~1.3x–1.6x faster**.
   - Direct migration to native `xlsxrb` streaming reader yields **~4.0x faster reads** and **~20.3% lower memory usage** on 1,000,000 cells.
4. **Xsv Migration**:
   - `xlsxrb-adapters (Xsv)` provides 100% drop-in API compatibility with `xsv` `1.4.1` (including `Xsv.open`, `sheet.each_row`, `sheet.parse_headers!`, and `sheet[r]`) while running **~2.8x–3.1x faster** and reducing GC churn by **~92.0%** (94 GC cycles vs. 1,179 GC cycles on 1,000,000 cells).
   - Upgrading from `xsv` to `xlsxrb-adapters (Xsv)` requires only updating gem requirements or namespaces.
5. **Creek Migration**:
   - `xlsxrb-adapters (Creek)` provides 100% drop-in API compatibility with `creek` `2.6.3` (including `Creek::Book.new`, `sheet.rows`, `sheet.simple_rows`, `sheet.rows_with_meta_data`, and `sheet.with_images`) while running **~1.3x–1.5x faster**, slashing peak memory by **~80.8%** (`158.0 MB` vs. `824.4 MB` on 1,000,000 cells), and cutting GC churn by **58.2%**.
6. **WriteXLSX Migration**:
   - `xlsxrb-adapters (WriteXLSX)` provides 100% drop-in API compatibility with `write_xlsx` `1.15.7` (including `WriteXLSX.new`, `add_worksheet`, `write_row`, formats, charts, utilities, and `read_string`) while executing **~1.2x–1.5x faster** and reducing GC cycles by **~46.2%** on 1,000,000 cells.
   - Direct migration to native `xlsxrb` streaming generation yields **~4.9x–7.2x faster throughput** with **~57.9% lower memory footprint** on 1,000,000 cells.

---

## 8. Reproducing Locally

Run the benchmark suite with:

```bash
# Run all migration benchmarks (default: 10,000 rows x 10 cols)
bundle exec ruby benchmark.rb 10000 10 all

# Run only Caxlsx migration benchmarks
bundle exec ruby benchmark.rb 10000 10 caxlsx

# Run only RubyXL migration benchmarks
bundle exec ruby benchmark.rb 10000 10 rubyxl

# Run only Roo migration benchmarks
bundle exec ruby benchmark.rb 10000 10 roo

# Run only Xsv migration benchmarks
bundle exec ruby benchmark.rb 10000 10 xsv

# Run only Creek migration benchmarks
bundle exec ruby benchmark.rb 10000 10 creek

# Run only WriteXLSX migration benchmarks
bundle exec ruby benchmark.rb 10000 10 write_xlsx
```
