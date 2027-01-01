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
- **Environment**: `xlsxrb 0.5.0`, `xlsxrb-adapters 0.5.0`, `ruby 4.1.0 (2026-12-25 revision 149c31e378) +PRISM [aarch64-linux]`.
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
| **`caxlsx` (4.5.0)** | Native Generative Tree | 5.425 s | 156.6 MB | 23.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Caxlsx)`** | **Caxlsx API + xlsxrb core** | **8.904 s** | **420.1 MB** | **44.0** | 0.6x (builder DOM) |
| **`xlsxrb-adapters (Caxlsx Streaming)`** | **Caxlsx DSL + Streaming Writer** | **0.728 s** | **68.8 MB** | **12.0** | **~7.5x faster** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 2.652 s | 327.7 MB | 18.0 | ~2.0x faster |
| `xlsxrb (Streaming)` | Native Streaming Writer | 0.610 s | 71.0 MB | 6.0 | ~8.9x faster |

---

### 1.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. caxlsx Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`caxlsx` (Original 4.5.0)** | 0.523 s | 39.6 MB | 10.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Caxlsx)`** | **0.863 s** | **96.0 MB** | **15.0** | 0.6x (builder DOM) |
| **`xlsxrb-adapters (Caxlsx Streaming)`** | **0.073 s** | **62.4 MB** | **1.0** | **~7.2x faster** |
| `xlsxrb (In-Memory)` | 0.246 s | 81.2 MB | 5.0 | ~2.1x faster |
| `xlsxrb (Streaming)` | 0.063 s | 59.6 MB | 0.0 | ~8.3x faster |

---

### 1.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. caxlsx Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`caxlsx` (Original 4.5.0)** | 0.063 s | 30.7 MB | 1.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Caxlsx)`** | **0.088 s** | **63.6 MB** | **1.0** | 0.7x (builder DOM) |
| **`xlsxrb-adapters (Caxlsx Streaming)`** | **0.010 s** | **60.9 MB** | **0.0** | **~6.3x faster** |
| `xlsxrb (In-Memory)` | 0.025 s | 57.2 MB | 0.0 | ~2.5x faster |
| `xlsxrb (Streaming)` | 0.009 s | 57.2 MB | 0.0 | ~7.0x faster |

---

## 2. RubyXL Migration Benchmarks (rubyXL vs. xlsxrb-adapters vs. xlsxrb)

### 2.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Write Performance (Generation & Export)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. rubyXL Speed | vs. rubyXL Memory |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (3.5.0)** | Native In-Memory DOM | 34.940 s | 2,206.8 MB | 92.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **RubyXL API + xlsxrb core** | **7.051 s** | **480.9 MB** | **33.0** | **~5.0x faster** | **78.2% reduced** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 2.652 s | 327.7 MB | 18.0 | ~13.2x faster | 85.2% reduced |
| `xlsxrb (Streaming)` | Native Streaming Writer | 0.610 s | 71.0 MB | 6.0 | ~57.3x faster | 96.8% reduced |

#### Read Performance (Parsing & Cell Iteration)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. rubyXL Speed | vs. rubyXL Memory |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (3.5.0)** | Native In-Memory DOM | 28.554 s | 1,869.7 MB | 116.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **RubyXL API + xlsxrb core** | **5.053 s** | **568.4 MB** | **26.0** | **~5.7x faster** | **69.6% reduced** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 3.159 s | 372.7 MB | 19.0 | ~9.0x faster | 80.1% reduced |
| `xlsxrb (Streaming)` | Native Streaming Reader | 1.951 s | 79.0 MB | 42.0 | ~14.6x faster | 95.8% reduced |

---

### 2.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. rubyXL Speed | vs. rubyXL Memory |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (Original 3.5.0)** | 2.233 s | 258.4 MB | 41.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **0.646 s** | **98.1 MB** | **10.0** | **~3.5x faster** | **62.0% reduced** |
| `xlsxrb (In-Memory)` | 0.246 s | 81.2 MB | 5.0 | ~9.1x faster | 68.6% reduced |
| `xlsxrb (Streaming)` | 0.063 s | 59.6 MB | 0.0 | ~35.4x faster | 76.9% reduced |

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. rubyXL Speed | vs. rubyXL Memory |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (Original 3.5.0)** | 2.115 s | 213.8 MB | 41.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **0.504 s** | **104.8 MB** | **6.0** | **~4.2x faster** | **51.0% reduced** |
| `xlsxrb (In-Memory)` | 0.236 s | 83.8 MB | 2.0 | ~9.0x faster | 60.8% reduced |
| `xlsxrb (Streaming)` | 0.197 s | 71.4 MB | 3.0 | ~10.7x faster | 66.6% reduced |

---

### 2.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. rubyXL Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (Original 3.5.0)** | 0.175 s | 52.3 MB | 11.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **0.060 s** | **64.1 MB** | **0.0** | **~2.9x faster** |
| `xlsxrb (In-Memory)` | 0.025 s | 57.2 MB | 0.0 | ~7.0x faster |
| `xlsxrb (Streaming)` | 0.009 s | 57.2 MB | 0.0 | ~19.4x faster |

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. rubyXL Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`rubyXL` (Original 3.5.0)** | 0.155 s | 50.0 MB | 10.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (RubyXL)`** | **0.043 s** | **60.8 MB** | **0.0** | **~3.6x faster** |
| `xlsxrb (In-Memory)` | 0.022 s | 57.2 MB | 0.0 | ~7.0x faster |
| `xlsxrb (Streaming)` | 0.020 s | 57.2 MB | 0.0 | ~7.8x faster |

---

## 3. Roo Migration Benchmarks (roo vs. xlsxrb-adapters vs. xlsxrb)

*Note: Official `roo` is an extraction and parsing library (read-only for XLSX). Accordingly, benchmarks evaluate file loading and row/cell streaming read throughput and memory footprint.*

### 3.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Read Performance (Parsing & Cell Iteration)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. roo Speed | vs. roo Memory |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`roo` (4.0.0)** | Official Roo Engine | 9.557 s | 129.5 MB | 108.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (Roo)`** | **Roo API + xlsxrb core** | **7.345 s** | **435.9 MB** | **69.0** | **~1.3x faster** | +236.6% (in-memory DOM) |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 3.159 s | 372.7 MB | 19.0 | ~3.0x faster | +187.8% |
| `xlsxrb (Streaming)` | Native Streaming Reader | 1.951 s | 79.0 MB | 42.0 | **~4.9x faster** | **39.0% reduced** |

---

### 3.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. roo Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`roo` (Original 4.0.0)** | 0.736 s | 57.2 MB | 24.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Roo)`** | **0.586 s** | **92.9 MB** | **21.0** | **~1.3x faster** |
| `xlsxrb (In-Memory)` | 0.236 s | 83.8 MB | 2.0 | ~3.1x faster |
| `xlsxrb (Streaming)` | 0.197 s | 71.4 MB | 3.0 | ~3.7x faster |

---

### 3.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. roo Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`roo` (Original 4.0.0)** | 0.076 s | 47.6 MB | 2.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Roo)`** | **0.047 s** | **60.2 MB** | **1.0** | **~1.6x faster** |
| `xlsxrb (In-Memory)` | 0.022 s | 57.2 MB | 0.0 | ~3.5x faster |
| `xlsxrb (Streaming)` | 0.020 s | 57.2 MB | 0.0 | ~3.8x faster |

---

## 4. Xsv Migration Benchmarks (xsv vs. xlsxrb-adapters vs. xlsxrb)

*Note: `xsv` is a fast, lightweight read-only XLSX streaming parser designed for extracting data from tabular worksheets. Benchmarks evaluate reading and cell value extraction.*

### 4.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Read Performance (Parsing & Cell Value Extraction)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. xsv Speed | vs. xsv GC Count |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`xsv` (1.4.1)** | Native C/Ruby Chunk Parser | 14.828 s | 69.6 MB | 727.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (Xsv)`** | **Xsv API + xlsxrb core** | **4.962 s** | **142.0 MB** | **184.0** | **~3.0x faster** | **74.7% reduced** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 3.159 s | 372.7 MB | 19.0 | ~4.7x faster | 97.4% reduced |
| `xlsxrb (Streaming)` | Native Streaming Reader | 1.951 s | 79.0 MB | 42.0 | ~7.6x faster | 94.2% reduced |

---

### 4.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. xsv Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`xsv` (Original 1.4.1)** | 1.378 s | 56.5 MB | 79.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Xsv)`** | **0.473 s** | **72.4 MB** | **26.0** | **~2.9x faster** |
| `xlsxrb (In-Memory)` | 0.236 s | 83.8 MB | 2.0 | ~5.8x faster |
| `xlsxrb (Streaming)` | 0.197 s | 71.4 MB | 3.0 | ~7.0x faster |

---

### 4.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. xsv Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`xsv` (Original 1.4.1)** | 0.136 s | 44.8 MB | 10.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Xsv)`** | **0.052 s** | **61.4 MB** | **2.0** | **~2.6x faster** |
| `xlsxrb (In-Memory)` | 0.022 s | 57.2 MB | 0.0 | ~6.2x faster |
| `xlsxrb (Streaming)` | 0.020 s | 57.2 MB | 0.0 | ~6.8x faster |

---

## 5. Creek Migration Benchmarks (creek vs. xlsxrb-adapters vs. xlsxrb)

### 5.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Read Performance

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. creek Speed | vs. creek Memory |
| :--- | :--- | :--- | :--- | :--- | :--- | :--- |
| **`creek` (2.6.3)** | Upstream Streaming Reader | 7.354 s | 819.8 MB | 213.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (Creek)`** | **Creek API + xlsxrb core** | **5.061 s** | **151.6 MB** | **189.0** | **~1.5x faster** | **81.5% reduced** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 3.159 s | 372.7 MB | 19.0 | ~2.3x faster | 54.5% reduced |
| `xlsxrb (Streaming)` | Native Streaming Reader | 1.951 s | 79.0 MB | 42.0 | ~3.8x faster | **90.4% reduced** |

---

### 5.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. creek Speed | vs. creek Memory |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`creek` (Original 2.6.3)** | 0.729 s | 110.2 MB | 73.0 | 1.0x (baseline) | 100% (baseline) |
| **`xlsxrb-adapters (Creek)`** | **0.476 s** | **68.5 MB** | **33.0** | **~1.5x faster** | **37.8% reduced** |
| `xlsxrb (In-Memory)` | 0.236 s | 83.8 MB | 2.0 | ~3.1x faster | 24.0% reduced |
| `xlsxrb (Streaming)` | 0.197 s | 71.4 MB | 3.0 | ~3.7x faster | 35.2% reduced |

---

### 5.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Read Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. creek Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`creek` (Original 2.6.3)** | 0.068 s | 40.0 MB | 6.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (Creek)`** | **0.051 s** | **59.2 MB** | **3.0** | **~1.3x faster** |
| `xlsxrb (In-Memory)` | 0.022 s | 57.2 MB | 0.0 | ~3.1x faster |
| `xlsxrb (Streaming)` | 0.020 s | 57.2 MB | 0.0 | ~3.4x faster |

---

## 6. WriteXLSX Migration Benchmarks (write_xlsx vs. xlsxrb-adapters vs. xlsxrb)

*Note: Official `write_xlsx` is a pure Ruby write-only Excel generation library ported from Perl's `Excel::Writer::XLSX`. Accordingly, benchmarks evaluate generation, cell formatting, and serialization throughput and memory efficiency.*

### 6.1 Large-Scale (1,000,000 cells: 100,000 rows × 10 cols)

#### Write Performance (Generation & Export)

| Library / Mode | Adapter / Engine | Time (Median) | Peak Memory (VmHWM) | GC Count | vs. write_xlsx Speed |
| :--- | :--- | :--- | :--- | :--- | :--- |
| **`write_xlsx` (1.15.7)** | Pure Ruby DOM / Perl Port | 4.523 s | 203.0 MB | 29.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (WriteXLSX)`** | **WriteXLSX API + xlsxrb core** | **3.869 s** | **555.1 MB** | **16.0** | **~1.2x faster (44.8% fewer GCs)** |
| `xlsxrb (In-Memory)` | Native `Xlsxrb::Elements` | 2.652 s | 327.7 MB | 18.0 | ~1.7x faster |
| `xlsxrb (Streaming)` | Native Streaming Writer | 0.610 s | 71.0 MB | 6.0 | **~7.4x faster (65.0% lower memory)** |

---

### 6.2 Medium-Scale (100,000 cells: 10,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. write_xlsx Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`write_xlsx` (Original 1.15.7)** | 0.421 s | 44.7 MB | 12.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (WriteXLSX)`** | **0.344 s** | **102.9 MB** | **5.0** | **~1.2x faster** |
| `xlsxrb (In-Memory)` | 0.246 s | 81.2 MB | 5.0 | ~1.7x faster |
| `xlsxrb (Streaming)` | 0.063 s | 59.6 MB | 0.0 | **~6.7x faster** |

---

### 6.3 Small-Scale (10,000 cells: 1,000 rows × 10 cols)

#### Write Performance

| Library | Time (Median) | Peak Memory | GC Count | vs. write_xlsx Speed |
| :--- | :--- | :--- | :--- | :--- |
| **`write_xlsx` (Original 1.15.7)** | 0.048 s | 29.7 MB | 1.0 | 1.0x (baseline) |
| **`xlsxrb-adapters (WriteXLSX)`** | **0.031 s** | **58.9 MB** | **0.0** | **~1.5x faster** |
| `xlsxrb (In-Memory)` | 0.025 s | 57.2 MB | 0.0 | ~1.9x faster |
| `xlsxrb (Streaming)` | 0.009 s | 57.2 MB | 0.0 | **~5.3x faster** |

---

## 7. Key Takeaways

1. **Caxlsx Migration**:
   - `xlsxrb-adapters (Caxlsx)` provides 100% drop-in API compatibility for existing caxlsx generation code with zero application changes (with higher DOM overhead on large writes: 0.6x–0.7x speed vs `caxlsx` due to `xlsxrb` immutable value objects).
   - `xlsxrb-adapters (Caxlsx Streaming)` offers **~6.3x–7.5x faster writes** with **56.1% lower peak memory** at 1,000,000 cells (`0.728 s`, `68.8 MB`), enabling massive report generation without RAM exhaustion.
2. **RubyXL Migration**:
   - `xlsxrb-adapters (RubyXL)` executes **~5.0x–5.7x faster** on 1,000,000 cells while reducing RAM consumption by **~70–78%** (`480.9 MB` vs. `2,206.8 MB` on write; `568.4 MB` vs. `1,869.7 MB` on read).
   - Full 100% compatibility with official `rubyXL` `3.5.0` RSpec suite (366/366) without any code changes in user applications.
3. **Roo Migration**:
   - `xlsxrb-adapters (Roo)` provides 100% drop-in API compatibility with official `roo` `4.0.0` (including `Roo::Excelx.new`, `Roo::Spreadsheet.open`, `cell`, and `each_row_streaming`) while running **~1.3x–1.6x faster**.
   - Direct migration to native `xlsxrb` streaming reader yields **~4.9x faster reads** and **~39.0% lower memory usage** on 1,000,000 cells.
4. **Xsv Migration**:
   - `xlsxrb-adapters (Xsv)` provides 100% drop-in API compatibility with `xsv` `1.4.1` (including `Xsv.open`, `sheet.each_row`, `sheet.parse_headers!`, and `sheet[r]`) while running **~2.6x–3.0x faster** and reducing GC churn by **~74.7%** (184 GC cycles vs. 727 GC cycles on 1,000,000 cells).
   - Upgrading from `xsv` to `xlsxrb-adapters (Xsv)` requires only updating gem requirements or namespaces.
5. **Creek Migration**:
   - `xlsxrb-adapters (Creek)` provides 100% drop-in API compatibility with `creek` `2.6.3` (including `Creek::Book.new`, `sheet.rows`, `sheet.simple_rows`, `sheet.rows_with_meta_data`, and `sheet.with_images`) while running **~1.3x–1.5x faster** and slashing peak memory by **~81.5%** (`151.6 MB` vs. `819.8 MB` on 1,000,000 cells).
6. **WriteXLSX Migration**:
   - `xlsxrb-adapters (WriteXLSX)` provides 100% drop-in API compatibility with `write_xlsx` `1.15.7` (including `WriteXLSX.new`, `add_worksheet`, `write_row`, formats, charts, utilities, and `read_string`) while executing **~1.2x–1.5x faster** and reducing GC cycles by **~44.8%** on 1,000,000 cells.
   - Direct migration to native `xlsxrb` streaming generation yields **~5.3x–7.4x faster throughput** with **~65.0% lower memory footprint** on 1,000,000 cells.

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
