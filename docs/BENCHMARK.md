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
- **Environment**: `xlsxrb 0.4.0`, `xlsxrb-adapters 0.4.0`, `ruby 4.1.0 (2026-12-25 revision 149c31e378) +PRISM [aarch64-linux]`.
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
| **`caxlsx` (4.5.0)** | Native Generative Tree | 5.341 s | 170.8 MB | 23.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Caxlsx)`** | **Caxlsx API + xlsxrb core** | **9.089 s** | **381.2 MB** | **68.0** | 0.6x (builder DOM) |
| **`xlsxrb-adapters (Caxlsx Streaming)`** | **Caxlsx DSL + Streaming Writer** | **0.659 s** | **70.5 MB** | **9.0** | **~8.1x faster** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 2.656 s | 291.7 MB | 17.0 | ~2.0x faster |
| `xlsxrb (Streaming)` | Native Streaming Writer | 0.619 s | 66.4 MB | 9.0 | ~8.6x faster |

---

### 1.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. caxlsx Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`caxlsx` (Original 4.5.0)** | 0.526 s | 41.4 MB | 9.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Caxlsx)`** | **0.859 s** | **95.1 MB** | **26.0** | 0.6x (builder DOM) |
| **`xlsxrb-adapters (Caxlsx Streaming)`** | **0.065 s** | **61.8 MB** | **0.0** | **~8.1x faster** |
| `xlsxrb (In-Memory)` | 0.248 s | 76.5 MB | 6.0 | ~2.1x faster |
| `xlsxrb (Streaming)` | 0.064 s | 58.4 MB | 0.0 | ~8.2x faster |

---

### 1.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. caxlsx Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`caxlsx` (Original 4.5.0)** | 0.062 s | 29.9 MB | 1.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Caxlsx)`** | **0.083 s** | **64.0 MB** | **1.0** | 0.7x (builder DOM) |
| **`xlsxrb-adapters (Caxlsx Streaming)`** | **0.009 s** | **56.3 MB** | **0.0** | **~6.9x faster** |
| `xlsxrb (In-Memory)` | 0.025 s | 53.9 MB | 0.0 | ~2.5x faster |
| `xlsxrb (Streaming)` | 0.008 s | 54.1 MB | 0.0 | ~7.8x faster |

---

## 2. RubyXL Migration Benchmarks (rubyXL vs. xlsxrb-adapters vs. xlsxrb)

### 2.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Write Performance (Generation & Export)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. rubyXL Speed | vs. rubyXL Memory |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (3.5.0)** | Native In-Memory DOM | 33.952 s | 2,194.3 MB | 100.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **RubyXL API + xlsxrb core** | **6.583 s** | **503.5 MB** | **23.0** | **~5.2x faster** | **77.1% reduced** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 2.656 s | 291.7 MB | 17.0 | ~12.8x faster | 86.7% reduced |
| `xlsxrb (Streaming)` | Native Streaming Writer | 0.619 s | 66.4 MB | 9.0 | ~54.8x faster | 97.0% reduced |

#### Read Performance (Parsing & Cell Iteration)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. rubyXL Speed | vs. rubyXL Memory |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (3.5.0)** | Native In-Memory DOM | 27.590 s | 1,867.6 MB | 114.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **RubyXL API + xlsxrb core** | **4.970 s** | **527.4 MB** | **25.0** | **~5.6x faster** | **71.8% reduced** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 2.534 s | 315.3 MB | 17.0 | ~10.9x faster | 83.1% reduced |
| `xlsxrb (Streaming)` | Native Streaming Reader | 1.968 s | 76.4 MB | 44.0 | ~14.0x faster | 95.9% reduced |

---

### 2.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. rubyXL Speed | vs. rubyXL Memory |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (Original 3.5.0)** | 2.284 s | 258.3 MB | 42.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **0.571 s** | **95.1 MB** | **9.0** | **~4.0x faster** | **63.2% reduced** |
| `xlsxrb (In-Memory)` | 0.248 s | 76.5 MB | 6.0 | ~9.2x faster | 70.4% reduced |
| `xlsxrb (Streaming)` | 0.064 s | 58.4 MB | 0.0 | ~35.7x faster | 77.4% reduced |

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. rubyXL Speed | vs. rubyXL Memory |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (Original 3.5.0)** | 2.038 s | 213.0 MB | 41.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **0.477 s** | **108.0 MB** | **6.0** | **~4.3x faster** | **49.3% reduced** |
| `xlsxrb (In-Memory)` | 0.223 s | 78.6 MB | 2.0 | ~9.1x faster | 63.1% reduced |
| `xlsxrb (Streaming)` | 0.194 s | 71.4 MB | 3.0 | ~10.5x faster | 66.5% reduced |

---

### 2.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. rubyXL Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (Original 3.5.0)** | 0.180 s | 50.0 MB | 13.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **0.069 s** | **62.2 MB** | **1.0** | **~2.6x faster** |
| `xlsxrb (In-Memory)` | 0.025 s | 53.9 MB | 0.0 | ~7.2x faster |
| `xlsxrb (Streaming)` | 0.008 s | 54.1 MB | 0.0 | ~22.5x faster |

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. rubyXL Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (Original 3.5.0)** | 0.152 s | 48.4 MB | 12.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **0.043 s** | **59.1 MB** | **0.0** | **~3.5x faster** |
| `xlsxrb (In-Memory)` | 0.022 s | 54.1 MB | 0.0 | ~6.9x faster |
| `xlsxrb (Streaming)` | 0.020 s | 54.6 MB | 0.0 | ~7.6x faster |

---

## 3. Roo Migration Benchmarks (roo vs. xlsxrb-adapters vs. xlsxrb)

*Note: Official `roo` is an extraction and parsing library (read-only for XLSX). Accordingly, benchmarks evaluate file loading and row/cell streaming read throughput and memory footprint.*

### 3.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Read Performance (Parsing & Cell Iteration)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. roo Speed | vs. roo Memory |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`roo` (4.0.0)** | Official Roo Engine | 9.763 s | 126.5 MB | 120.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (Roo)`** | **Roo API + xlsxrb core** | **6.898 s** | **491.2 MB** | **65.0** | **~1.4x faster** | +288.3% (in-memory DOM) |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 2.534 s | 315.3 MB | 17.0 | ~3.9x faster | +149.2% |
| `xlsxrb (Streaming)` | Native Streaming Reader | 1.968 s | 76.4 MB | 44.0 | **~5.0x faster** | **39.6% reduced** |

---

### 3.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. roo Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`roo` (Original 4.0.0)** | 0.755 s | 54.4 MB | 33.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Roo)`** | **0.549 s** | **95.4 MB** | **19.0** | **~1.4x faster** |
| `xlsxrb (In-Memory)` | 0.223 s | 78.6 MB | 2.0 | ~3.4x faster |
| `xlsxrb (Streaming)` | 0.194 s | 71.4 MB | 3.0 | ~3.9x faster |

---

### 3.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. roo Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`roo` (Original 4.0.0)** | 0.078 s | 46.1 MB | 2.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Roo)`** | **0.047 s** | **59.8 MB** | **1.0** | **~1.7x faster** |
| `xlsxrb (In-Memory)` | 0.022 s | 54.1 MB | 0.0 | ~3.5x faster |
| `xlsxrb (Streaming)` | 0.020 s | 54.6 MB | 0.0 | ~3.9x faster |

---

## 4. Xsv Migration Benchmarks (xsv vs. xlsxrb-adapters vs. xlsxrb)

*Note: `xsv` is a fast, lightweight read-only XLSX streaming parser designed for extracting data from tabular worksheets. Benchmarks evaluate reading and cell value extraction.*

### 4.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Read Performance (Parsing & Cell Value Extraction)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. xsv Speed | vs. xsv GC Count |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`xsv` (1.4.1)** | Native C/Ruby Chunk Parser | 14.447 s | 67.5 MB | 849.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (Xsv)`** | **Xsv API + xlsxrb core** | **5.708 s** | **136.7 MB** | **268.0** | **~2.5x faster** | **68.4% reduced** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 2.534 s | 315.3 MB | 17.0 | ~5.7x faster | 98.0% reduced |
| `xlsxrb (Streaming)` | Native Streaming Reader | 1.968 s | 76.4 MB | 44.0 | ~7.3x faster | 94.8% reduced |

---

### 4.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. xsv Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`xsv` (Original 1.4.1)** | 1.384 s | 53.6 MB | 84.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Xsv)`** | **0.555 s** | **70.8 MB** | **34.0** | **~2.5x faster** |
| `xlsxrb (In-Memory)` | 0.223 s | 78.6 MB | 2.0 | ~6.2x faster |
| `xlsxrb (Streaming)` | 0.194 s | 71.4 MB | 3.0 | ~7.1x faster |

---

### 4.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. xsv Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`xsv` (Original 1.4.1)** | 0.141 s | 44.7 MB | 10.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Xsv)`** | **0.062 s** | **60.1 MB** | **3.0** | **~2.3x faster** |
| `xlsxrb (In-Memory)` | 0.022 s | 54.1 MB | 0.0 | ~6.4x faster |
| `xlsxrb (Streaming)` | 0.020 s | 54.6 MB | 0.0 | ~7.0x faster |

---

## 5. Creek Migration Benchmarks (creek vs. xlsxrb-adapters vs. xlsxrb)

### 5.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Read Performance

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. creek Speed | vs. creek Memory |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`creek` (2.6.3)** | Upstream Streaming Reader | 7.326 s | 820.4 MB | 211.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (Creek)`** | **Creek API + xlsxrb core** | **5.506 s** | **150.7 MB** | **212.0** | **~1.3x faster** | **81.6% reduced** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 2.534 s | 315.3 MB | 17.0 | ~2.9x faster | 61.6% reduced |
| `xlsxrb (Streaming)` | Native Streaming Reader | 1.968 s | 76.4 MB | 44.0 | ~3.7x faster | **90.7% reduced** |

---

### 5.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. creek Speed | vs. creek Memory |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`creek` (Original 2.6.3)** | 0.633 s | 110.9 MB | 67.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (Creek)`** | **0.534 s** | **70.4 MB** | **30.0** | **~1.2x faster** | **36.5% reduced** |
| `xlsxrb (In-Memory)` | 0.223 s | 78.6 MB | 2.0 | ~2.8x faster | 29.1% reduced |
| `xlsxrb (Streaming)` | 0.194 s | 71.4 MB | 3.0 | ~3.3x faster | 35.6% reduced |

---

### 5.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. creek Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`creek` (Original 2.6.3)** | 0.071 s | 39.7 MB | 7.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Creek)`** | **0.060 s** | **61.7 MB** | **2.0** | **~1.2x faster** |
| `xlsxrb (In-Memory)` | 0.022 s | 54.1 MB | 0.0 | ~3.2x faster |
| `xlsxrb (Streaming)` | 0.020 s | 54.6 MB | 0.0 | ~3.5x faster |

---

## 6. WriteXLSX Migration Benchmarks (write_xlsx vs. xlsxrb-adapters vs. xlsxrb)

*Note: Official `write_xlsx` is a pure Ruby write-only Excel generation library ported from Perl's `Excel::Writer::XLSX`. Accordingly, benchmarks evaluate generation, cell formatting, and serialization throughput and memory efficiency.*

### 6.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Write Performance (Generation & Export)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. write_xlsx Speed |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`write_xlsx` (1.15.7)** | Pure Ruby DOM / Perl Port | 4.448 s | 206.2 MB | 33.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (WriteXLSX)`** | **WriteXLSX API + xlsxrb core** | **3.770 s** | **522.7 MB** | **17.0** | **~1.2x faster (48.5% fewer GCs)** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 2.656 s | 291.7 MB | 17.0 | ~1.7x faster |
| `xlsxrb (Streaming)` | Native Streaming Writer | 0.619 s | 66.4 MB | 9.0 | **~7.2x faster (67.8% lower memory)** |

---

### 6.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. write_xlsx Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`write_xlsx` (Original 1.15.7)** | 0.423 s | 44.5 MB | 13.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (WriteXLSX)`** | **0.331 s** | **98.1 MB** | **5.0** | **~1.3x faster** |
| `xlsxrb (In-Memory)` | 0.248 s | 76.5 MB | 6.0 | ~1.7x faster |
| `xlsxrb (Streaming)` | 0.064 s | 58.4 MB | 0.0 | **~6.6x faster** |

---

### 6.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. write_xlsx Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`write_xlsx` (Original 1.15.7)** | 0.047 s | 29.3 MB | 2.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (WriteXLSX)`** | **0.031 s** | **57.2 MB** | **0.0** | **~1.5x faster** |
| `xlsxrb (In-Memory)` | 0.025 s | 53.9 MB | 0.0 | ~1.9x faster |
| `xlsxrb (Streaming)` | 0.008 s | 54.1 MB | 0.0 | **~5.9x faster** |

---

## 7. Key Takeaways

1. **Caxlsx Migration**:
   - `xlsxrb-adapters (Caxlsx)` provides 100% drop-in API compatibility for existing caxlsx generation code with zero application changes (with higher DOM overhead on large writes: 0.6x–0.7x speed vs `caxlsx` due to `xlsxrb` immutable value objects).
   - `xlsxrb-adapters (Caxlsx Streaming)` offers **~6.9x–8.1x faster writes** with **58.7% lower peak memory** at 1,000,000 cells (`0.659 s`, `70.5 MB`), enabling massive report generation without RAM exhaustion.
2. **RubyXL Migration**:
   - `xlsxrb-adapters (RubyXL)` executes **~5.2x–5.6x faster** on 1,000,000 cells while reducing RAM consumption by **~72–77%** (`503.5 MB` vs. `2,194.3 MB` on write; `527.4 MB` vs. `1,867.6 MB` on read).
   - Full 100% compatibility with official `rubyXL` `3.5.0` RSpec suite (366/366) without any code changes in user applications.
3. **Roo Migration**:
   - `xlsxrb-adapters (Roo)` provides 100% drop-in API compatibility with official `roo` `4.0.0` (including `Roo::Excelx.new`, `Roo::Spreadsheet.open`, `cell`, and `each_row_streaming`) while running **~1.4x–1.7x faster**.
   - Direct migration to native `xlsxrb` streaming reader yields **~5.0x faster reads** and **~39.6% lower memory usage** on 1,000,000 cells.
4. **Xsv Migration**:
   - `xlsxrb-adapters (Xsv)` provides 100% drop-in API compatibility with `xsv` `1.4.1` (including `Xsv.open`, `sheet.each_row`, `sheet.parse_headers!`, and `sheet[r]`) while running **~2.3x–2.5x faster** and reducing GC churn by **~68.4%** (268 GC cycles vs. 849 GC cycles on 1,000,000 cells).
   - Upgrading from `xsv` to `xlsxrb-adapters (Xsv)` requires only updating gem requirements or namespaces.
5. **Creek Migration**:
   - `xlsxrb-adapters (Creek)` provides 100% drop-in API compatibility with `creek` `2.6.3` (including `Creek::Book.new`, `sheet.rows`, `sheet.simple_rows`, `sheet.rows_with_meta_data`, and `sheet.with_images`) while running **~1.2x–1.3x faster** and slashing peak memory by **~81.6%** (`150.7 MB` vs. `820.4 MB` on 1,000,000 cells).
6. **WriteXLSX Migration**:
   - `xlsxrb-adapters (WriteXLSX)` provides 100% drop-in API compatibility with `write_xlsx` `1.15.7` (including `WriteXLSX.new`, `add_worksheet`, `write_row`, formats, charts, utilities, and `read_string`) while executing **~1.2x–1.5x faster** and reducing GC cycles by **~48.5%** on 1,000,000 cells.
   - Direct migration to native `xlsxrb` streaming generation yields **~5.9x–7.2x faster throughput** with **~67.8% lower memory footprint** on 1,000,000 cells.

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
