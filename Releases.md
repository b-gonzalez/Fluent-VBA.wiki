In this page I'll describe the structure of the releases. The releases include three folders: a distributions folder, a test_files folder, and a bin folder.

# Distributions folder

The distributions folder contains Office distribution files for all of the major Office applications. Some of the Office applications have multiple files. These additional files were added for applications that require these files to be used as add-ins.

# test_files folder

Test files are files that you can open and add reference to the files in the distribution files. You can also add references to files that contain VBA code you'd like to test.

# bin folder

The bin folder contains compiled 32-bit and 64-bit twin_basic DLLs. It also contains a PowerShell script called register_tb_dll that can be used to register these dlls.

Although I provide the DLLs for convenience, you are capable of building them yourself from the source files using one of two methods:

1. Download TwinBasic if it is not on your system. Run TwinBasic.exe as an administrator. Open the fluent_vba_tb.twinproj located in  .\Source\twin_basic. Once open, select the 32-bit or 64-bit option in the twin_basic editor. Finally, select File > Build. This will create and register the dll on your system for use with Fluent VBA.
2. If you'd prefer to build everything from scratch by yourself you could run TwinBasic as administrator, create a new dll, import all of cls files in the Source folder except zUdeEvents.cls into the sources folder in the TwinBasic IDE, import the AppObj.twin and FluentVBA.twin files in the \Source\twin_basic folder into the sources folder in the TwinBasic IDE, and add references to the Microsoft Excel and Scripting libraries. After all of that is complete, select the bitness you want from the TwinBasic IDE and finally, select file > Build.