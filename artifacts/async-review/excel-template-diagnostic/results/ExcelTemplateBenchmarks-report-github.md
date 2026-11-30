```

BenchmarkDotNet v0.16.0-preview.2, Windows 11 (10.0.26300.9974)
AMD Ryzen 7 5700G with Radeon Graphics 3.79GHz, 1 CPU, 16 logical and 8 physical cores
Memory: 31.34 GB Total, 5.01 GB Available
.NET SDK 11.0.100
  [Host]    : .NET 11.0.0 (11.0.0, 11.0.26.53018), X64 RyuJIT x86-64-v3
  MediumRun : .NET 11.0.0 (11.0.0, 11.0.26.53018), X64 RyuJIT x86-64-v3

Job=MediumRun  IterationCount=15  LaunchCount=2  
WarmupCount=10  

```
| Method           | Rows   | Mean | Error | Ratio | RatioSD | Alloc Ratio |
|----------------- |------- |-----:|------:|------:|--------:|------------:|
| QuickExcel_Sync  | 100000 |   NA |    NA |     ? |       ? |           ? |
| QuickExcel_Async | 100000 |   NA |    NA |     ? |       ? |           ? |
| MiniExcel_Sync   | 100000 |   NA |    NA |     ? |       ? |           ? |

Benchmarks with issues:
  ExcelTemplateBenchmarks.QuickExcel_Sync: MediumRun(IterationCount=15, LaunchCount=2, WarmupCount=10) [Rows=100000]
  ExcelTemplateBenchmarks.QuickExcel_Async: MediumRun(IterationCount=15, LaunchCount=2, WarmupCount=10) [Rows=100000]
  ExcelTemplateBenchmarks.MiniExcel_Sync: MediumRun(IterationCount=15, LaunchCount=2, WarmupCount=10) [Rows=100000]
