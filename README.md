# Geo Tools for data processing
## Changelog
```txt
2015-04-18	First version, binding previous functions
2015-05-01	Improve performance of XYZ Convertor
2015-05-05	Improve UI, Auto focus, Folder drag drop and rewrite SeismicMapping helper
2015-05-26	Improve PDF Maker procedures and object conversion
2015-05-30	Merge and Split CNV now support Maggy CNV
2015-06-01	Improve array conversion method for Geotiff tool
2015-06-10	Update and embed BitMiracle.LibTiff.NET 2.4.511 for Geotiff tool
2015-07-20	Add PC to CNV function, converting PUFI and Vessel Gyro from PC to CNV
2015-07-21	Improve file writing method
2015-08-12	Fix reading fix numbers from Filtered CNV
2016-07-01	Lib update, Rebuild with VS2015 Win10
2016-07-02	Update PDF Maker with Office 2016 Interop
2017-09-25	New function to Re-calculate and Smooth CMG on CNV files
2018-03-23	New function to Import GeoTiff to AutoCAD, Invert XYZ/DTM file
2018-05-21	Bug fix on Re-calculate CMG near zero degree
2018-11-08	Bug fix on CMG during Split (near zero degree)
2018-12-10	Implement INI parameters of last path and CMG smooth window size
2019-01-14	GDAL ASCII Gridded XYZ Output (X Y Depth) to (X Y Elevation, and sorted by Y)
2019-05-20	Get Fix Positions From Active Drawing of AutoCAD directly for updating fenwdkpro
2019-07-07	Function to Insert SBP Image to AutoCAD Active layer (requires valid fenwdkpro)
2020-03-25	Update GeoTiff module to read GeoTiff tag first, bug fix on TFW maker
2020-07-31	Improve filename checker for Merging CNV file
2021-03-29	Support newer CNV format
2022-01-17	Support GeoJPG (with JGW file)
2022-01-19	Optimize the GeoJPG dimension reader
2022-04-20	Renew PC to CNV function
2023-05-30	Rebuild with Office 14 Interop
2023-07-14	Rebuild with VS2022 .NET FW v4.8 and embed Office Interop library
2023-07-18	Remove Office Interop library, use Late Binding method
2024-07-26	Bugfix CNV.ToString function with -9999 WD
2025-04-19	Bugfix XYZ class which was ignoring 99.00m WD value in XYZ/DTM
2026-12-14	Support Maggy CNV with record number = line number
```
