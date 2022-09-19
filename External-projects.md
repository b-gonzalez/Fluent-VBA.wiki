# Using Fluent VBA in an external Excel project

All of the class modules in Fluent VBA are PublicNotCreatable. So the project can be used as a reference in other projects. If you plan on doing this I'd recommend doing the following:

1. Create a testing file that will reference the Fluent VBA workbook and the file containing the code to be tested
2. In the VBA project's references for the testing file, reference both the Fluent VBA workbook and the file containing the code to be tested.
3. Create a testing procedure that has a variable that has the type of cFluent or cFluentOf.
4. Instantiate this variable using the MakeFluent function or the MakeFluentOf function for cFluent or cFluentOf types respectively.
5. Write your tests.

# Using Fluent VBA in non-Excel applications

## Building from the Source files

The Distribution directory of the Fluent VBA project only contains one file. This is an Excel file of the .xlsm format that contains the various .bas and .cls files. The xlsm cannot be referenced in non-Excel application (e.g. in an Access accdb file.) In order to use Fluent VBA in such a project, you have to add the macros to a project yourself. This can be done easily by dragging and dropping the .bas and .cls files from the Distribution directory in the Fluent VBA project. In addition to that, you also need to make a reference to the Microsoft Excel Object Library and the Microsoft Scripting Runtime library. If you did those things, the file should be able to use the Fluent VBA project. I've tested this so far in Access, Outlook, Word, and PowerPoint. All of them look like they work so far.

## Using the distribution files

After some time struggling with PowerShell, including a nasty bug related to getting the GUID for the Microsoft Excel Object Library, I've now created the Office files dynamically. These new Office files have:

1. All of the modules from the source directory imported
2. References added for the Microsoft Excel Object Library and the Microsoft Scripting runtime library.

So you should be able to reference these any of these files in an any external project you'd like. You can also make copies of the files or use these files directly. The only file I won't be providing is for Outlook. If you want to use Fluent VBA with Outlook, you'll have to build from the source files. 

The files are not currently pushed to the repository but they will be shortly. The file build the distribution files is the Create Office Files and import VBA modules.ps1 file. This is located in the source directory. If you run this file, you should be able to build them as well. However, you may need to trust access to the VBA project object model in order for it to work correctly. This may need to be done for Excel, Word, and PowerPoint.

### Known bugs

There are currently two bugs with the PowerShell file:

1. PowerPoint files are not closing properly. So they remain open after the script is run.
2. Access imported modules are not being saved correctly. So you have to save them to the database when the file is opened. You can just hold the enter key on your keyboard to do this. Although naturally it's annoying. I've tried a few different approaches to fix this but none have worked so far.