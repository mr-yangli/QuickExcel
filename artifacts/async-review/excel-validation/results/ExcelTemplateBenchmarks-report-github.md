```

BenchmarkDotNet v0.16.0-preview.2, Windows 11 (10.0.26300.9974)
AMD Ryzen 7 5700G with Radeon Graphics 3.79GHz, 1 CPU, 16 logical and 8 physical cores
Memory: 31.34 GB Total, 7.05 GB Available
.NET SDK 11.0.100
  [Host]    : .NET 11.0.0 (11.0.0, 11.0.26.53018), X64 RyuJIT x86-64-v3
  Dry       : .NET 11.0.0 (11.0.0, 11.0.26.53018), X64 RyuJIT x86-64-v3
  MediumRun : .NET 11.0.0 (11.0.0, 11.0.26.53018), X64 RyuJIT x86-64-v3


```
| Method           | Job       | IterationCount | LaunchCount | RunStrategy | UnrollFactor | WarmupCount | Rows   | Mean           | Error        | StdDev       | Ratio | RatioSD | Gen0       | Gen1       | Gen2      | Allocated    | Alloc Ratio |
|----------------- |---------- |--------------- |------------ |------------ |------------- |------------ |------- |---------------:|-------------:|-------------:|------:|--------:|-----------:|-----------:|----------:|-------------:|------------:|
| QuickExcel_Sync  | Dry       | 1              | 1           | ColdStart   | 1            | Default     | 100000 | 1,672,938.9 μs |           NA |      0.00 μs |  1.00 |    0.00 | 66000.0000 | 21000.0000 | 1000.0000 | 599978.12 KB |       1.000 |
| QuickExcel_Async | Dry       | 1              | 1           | ColdStart   | 1            | Default     | 100000 | 1,624,128.2 μs |           NA |      0.00 μs |  0.97 |    0.00 | 66000.0000 | 21000.0000 | 1000.0000 | 599975.08 KB |       1.000 |
| MiniExcel_Sync   | Dry       | 1              | 1           | ColdStart   | 1            | Default     | 100000 |    25,036.9 μs |           NA |      0.00 μs |  0.01 |    0.00 |          - |          - |         - |    153.34 KB |       0.000 |
|                  |           |                |             |             |              |             |        |                |              |              |       |         |            |            |           |              |             |
| QuickExcel_Sync  | MediumRun | 15             | 2           | Default     | 16           | 10          | 100000 |   946,459.9 μs | 18,622.01 μs | 27,295.90 μs | 1.000 |    0.00 | 69000.0000 | 24000.0000 | 4000.0000 |  599976.2 KB |       1.000 |
| QuickExcel_Async | MediumRun | 15             | 2           | Default     | 16           | 10          | 100000 |   934,036.7 μs | 16,729.79 μs | 25,040.37 μs | 0.988 |    0.04 | 69000.0000 | 24000.0000 | 4000.0000 | 599976.66 KB |       1.000 |
| MiniExcel_Sync   | MediumRun | 15             | 2           | Default     | 16           | 10          | 100000 |       952.2 μs |     19.64 μs |     27.54 μs | 0.001 |    0.00 |    17.5781 |    15.6250 |         - |    152.81 KB |       0.000 |
