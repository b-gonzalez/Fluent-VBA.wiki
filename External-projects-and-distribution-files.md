# Using Fluent VBA in an external projects

All of the class modules in Fluent VBA are PublicNotCreatable. So the project can be used as a reference in other projects. If you want to use Fluent VBA in an external project, you have to use the same type of Office file that contains your code to be tested. So if you have VBA code written in Excel that you want to test, you have to use the Fluent VBA.xlsm file (or a similar Excel file). If you try to use one from a different application (e.g. Fluent VBA.docm), the reference will not work. 

If you plan on using Fluent VBA in an external project, I'd recommend doing the following:

1. Create a testing file that will reference the Fluent VBA workbook and the file containing the code to be tested
2. In the VBA project's references for the testing file, reference both the Fluent VBA workbook and the file containing the code to be tested.
3. Create a testing procedure that has a variable that has the type of cFluent or cFluentOf.
4. Instantiate this variable using the MakeFluent function or the MakeFluentOf function for cFluent or cFluentOf types respectively.
5. Write your tests.

# Using the distribution files

After some time struggling with PowerShell, including a nasty bug related to getting the GUID for the Microsoft Excel Object Library, I've now created the Office files dynamically. The Office applications that now incorporate Fluent VBA are: Excel, Word, PowerPoint, and Access. These new Office files have:

1. All of the modules from the source directory imported
2. References added for the Microsoft Excel Object Library (for non-Excel applications) and the Microsoft Scripting runtime library.

So you should be able to reference these any of these files in an any external project you'd like. You can also make copies of the files or use these files directly. The only file I won't be providing is for Outlook. If you want to use Fluent VBA with Outlook, you'll have to build from the source files.

# Building your own distribution files using the PowerShell scripts 

The file that builds the distribution files in the releases is the Create Office Files.ps1 file. This is located in the Source directory. If you run this file, you should be able to build them as well. However, you need to trust access to the VBA project object model in order for it to work correctly. This may need to be done for Excel, Word, and PowerPoint.

# Building your own distribution files manually

If you want to create an Office file containing the Fluent VBA code manually yourself, you can do that as well. In order to do this you need to do two things: 

1. First you need to drag and drop the files from the Source directory into the VBE for the Office file you want to contain the Fluent VBA code (e.g. Excel, Access, etc.)

2. Secondly, you need to Fluent VBA's library references in the Visual Basic Editor (VBE). Fluent VBA has Microsoft Scripting Runtime as a reference. It also requires a reference to the Microsoft Excel Object Library for non-Excel applications.