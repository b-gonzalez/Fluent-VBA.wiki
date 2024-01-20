Since I have multiple PowerShell scripts that I use for Fluent VBA, I thought I'd take some time to discuss how they're used in the project.

# Scripts overview

## Create compressed files and new release

This script is used to create the distribution archive file from the distribution directory and publishes this file to GitHub

## Create Office Files

This script is used to create the distribution files that are in the distribution directory. This is mostly done using COM APIs. As a result of that, the script may not be usable on macs. I am currently looking into alternatives for this using OpenXML. You can see a discussion of this in "Create Office Files OpenXML" in the next section.

**NOTE**: This script requires "Trust access to the VBA project object model" to be enabled on Excel, PowerPoint, and Word (Access does not require this.) Without this setting enabled, the step that imports the .bas and .cls files from the source directory will fail.

## Create Office Files OpenXML

This is a draft of a new script that can be used to make the distribution files. This script mainly uses the OpenXML .NET library using C# code that's compiled in PowerShell to accomplish this. The script is still a work in progress. But I've done testing on xlsm, docm, and pptm files and they all appear to be working as expected. However, additional work is needed. For additional details, please see the "OpenXML with C#" section in the "other topics" section.

## Export Modules from Office Files

This script exports the modules from the source office file. This script was mainly written so that I can do the whole import and export process programmatically. Initially, the files were exported using Rubberduck VBA. So the process was a mix of code and manual exporting. It does have a few advantages over Rubberduck however: 

This script has over Rubberduck is that Rubberduck exports every object in the project. Export Modules allows you to specify which modules you want using an enum called VbaType. So you can avoid the .doccls modules that rubberduck would otherwise export.

The script also has a switch parameter called DeleteOutputContents. This is a switch parameter. So it will delete all contents if it is provided. Rubberduck will overwrite the files that were previously in the directory, but only if they have the same name. So if you renamed a module, the old version will still be in the output directory.

## Functions

This script contains various functions for making the office files as well as docstrings for how the functions are used. These functions use get in their name to specify the office file they create e.g. get-Excel, get-Word, etc. There's also a helper function I have called get-ExcelGuid. This function is used to get the GUID for the Microsoft Excel library. The library used for this is dynamic and is typically updated with every version of Excel. So I can't use a static library like I use for some of the other libraries (e.g. the Scripting library).

# Other topics

## OpenXML with C#

I have now created a draft of the Create Office Files OpenXML.ps1 file. The script is currently just an MVP and needs additional work. I initially expected this to take some time. But I was able to find and adapt most of the code required to do this. So I was able to do some research and write a script that does this within a day or so. The script is similar to the original Create Office Files script but it works a bit differently.

The original script used COM objects. While this is fine in Windows, you are unable to use COM objects on mac. So that was the motivation for developing this script. This new script uses OpenXML which should be cross platform. One advantage of the original script that uses COM objects is that it's able to import the .bas files directly. OpenXML is not capable of doing that (AFAIK.) Instead, you have to copy a VBA project from another file instead. This is a bit hacky, but I don't currently know of any better alternatives.

I think using OpenXML is probably the best and most flexible solution. Excel Interop APIs are cross-platform and they looked like they could be a good alternative to OpenXML. Unfortunately, to import .bas or .cls files, you need to use the Microsoft Visual Basic for Extensibility library. And this library is **not** cross-platform. So the options are somewhat limited here. One alternative may be to use [ImportExcel](https://github.com/dfinke/ImportExcel) module as well. If ImportExcel also uses VBIDE under the hood it will run into the same issues. So I will have to confirm that with the developer.