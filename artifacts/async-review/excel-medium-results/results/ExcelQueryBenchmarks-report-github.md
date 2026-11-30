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
| Method          | Rows   | Mean     | Error   | StdDev   | Ratio | RatioSD | Gen0        | Gen1     | Allocated | Alloc Ratio |
|---------------- |------- |---------:|--------:|---------:|------:|--------:|------------:|---------:|----------:|------------:|
| QuickExcel_Sync | 100000 | 305.9 ms | 4.00 ms |  5.98 ms |  1.00 |    0.00 |  18000.0000 | 500.0000 | 144.35 MB |        1.00 |
| MiniExcel_Sync  | 100000 | 775.7 ms | 7.41 ms | 10.39 ms |  2.54 |    0.06 | 102000.0000 |        - | 817.54 MB |        5.66 |
