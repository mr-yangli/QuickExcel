```

BenchmarkDotNet v0.16.0-preview.2, Windows 11 (10.0.26300.9974)
AMD Ryzen 7 5700G with Radeon Graphics 3.79GHz, 1 CPU, 16 logical and 8 physical cores
Memory: 31.34 GB Total, 9.4 GB Available
.NET SDK 11.0.100
  [Host]    : .NET 11.0.0 (11.0.0, 11.0.26.53018), X64 RyuJIT x86-64-v3
  MediumRun : .NET 11.0.0 (11.0.0, 11.0.26.53018), X64 RyuJIT x86-64-v3

Job=MediumRun  IterationCount=15  LaunchCount=2  
WarmupCount=10  

```
| Method           | Rows   | Mean     | Error   | StdDev  | Ratio | RatioSD | Gen0       | Gen1      | Gen2      | Allocated | Alloc Ratio |
|----------------- |------- |---------:|--------:|--------:|------:|--------:|-----------:|----------:|----------:|----------:|------------:|
| QuickExcel_Sync  | 100000 | 259.2 ms | 3.17 ms | 4.65 ms |  1.00 |    0.00 | 10000.0000 | 2000.0000 | 2000.0000 | 120.91 MB |        1.00 |
| QuickExcel_Async | 100000 | 261.0 ms | 4.70 ms | 7.04 ms |  1.01 |    0.03 | 10000.0000 | 2000.0000 | 2000.0000 | 120.91 MB |        1.00 |
| MiniExcel_Sync   | 100000 | 577.6 ms | 5.48 ms | 8.20 ms |  2.23 |    0.05 | 94000.0000 | 1000.0000 |         - | 753.62 MB |        6.23 |
