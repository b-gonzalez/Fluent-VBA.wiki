Since I have multiple PowerShell scripts that I use for Fluent VBA, I thought I'd take some time to discuss how they're used in the project.

# Scripts overview

## Create compressed files and new release

This script is used to create the distribution archive file from the distribution directory and publish this file to GitHub

## Create Office Files

This script is used to create the distribution files that are in the distribution directory. This is mostly done using COM objects. As a result of that, the script cannot be used on macs. For additional options on the mac for Excel, please see the "usage on mac" section in the "other topics" section.

## Export Modules from Office Files

This script exports the modules from the source office file.This script was mainly written so that I can do the whole import and export process programmatically. Initially, the files were exported using Rubberduck VBA. So the process was a mix of code and manual exporting. It does have a few advantages over Rubberduck however: 

This script has over Rubberduck is that Rubberduck exports every object in the project. Export Modules allows you to specify which modules you want using an enum called VbaType. So you can avoid the .doccls modules that rubberduck would otherwise export.

The script also has a switch parameter called DeleteOutputContents. This is a switch parameter. So it will delete all contents if it is provided. Rubberduck will overwrite the files that were previously in the directory, but only if they have the same name. So if you renamed a module, the old version will still be in the output directory.

## Functions

This script contains various functions for making the office files as well as docstrings for how the functions are used. These functions use get in their name to specify the office file they create e.g. get-Excel, get-Word, etc. There's also a helper function I have called get-ExcelGuid. This function is used to get the GUID for the Microsoft Excel library. The library used for this is dynamic and is typically updated with every version of Excel. So I can't use a static library like I use for some of the other libraries (e.g. the Scripting library).

# Other topics

## Usage on Mac

While I don't have a script handy for it right now, I will be adding a file soon that will create an Excel office file that will be cross-platform. This script will be using the excellent [ImportExcel](https://github.com/dfinke/ImportExcel) module. 

Unfortunately, as of now, only Excel will be supported since it does not seem there is an equivalent ImportWord, ImportPowerPoint, etc.