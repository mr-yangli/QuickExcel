```

BenchmarkDotNet v0.16.0-preview.2, Windows 11 (10.0.26300.9974)
AMD Ryzen 7 5700G with Radeon Graphics 3.79GHz, 1 CPU, 16 logical and 8 physical cores
Memory: 31.34 GB Total, 7.02 GB Available
.NET SDK 11.0.100
  [Host]    : .NET 11.0.0 (11.0.0, 11.0.26.53018), X64 RyuJIT x86-64-v3
  MediumRun : .NET 11.0.0 (11.0.0, 11.0.26.53018), X64 RyuJIT x86-64-v3

Job=MediumRun  IterationCount=15  LaunchCount=2  
WarmupCount=10  

```
| Method           | Rows   | Mean     | Error   | StdDev  | Ratio | RatioSD | Gen0       | Gen1     | Gen2     | Allocated | Alloc Ratio |
|----------------- |------- |---------:|--------:|--------:|------:|--------:|-----------:|---------:|---------:|----------:|------------:|
| QuickExcel_Sync  | 100000 | 116.8 ms | 1.25 ms | 1.83 ms |  1.00 |    0.00 | 12250.0000 | 500.0000 | 500.0000 | 101.22 MB |        1.00 |
| QuickExcel_Async | 100000 | 120.0 ms | 3.71 ms | 5.44 ms |  1.03 |    0.05 | 12200.0000 | 400.0000 | 400.0000 | 101.22 MB |        1.00 |
| MiniExcel_Sync   | 100000 | 216.3 ms | 2.07 ms | 2.97 ms |  1.85 |    0.04 | 27000.0000 | 666.6667 | 666.6667 | 225.86 MB |        2.23 |
