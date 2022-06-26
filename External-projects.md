# Using Fluent VBA in an external project

All of the class modules in Fluent VBA are PublicNotCreatable. So the project can be used as a reference in other projects. If you plan on doing this I'd recommend doing the following:

1. Create a testing file that will reference the Fluent VBA workbook and the file containing the code to be tested
2. In the VBA projects references for the testing file, reference both the Fluent VBA workbook and the file containing the code to be tested.
3. Create a testing procedure that has a variable that has the type of cFluent or cFluentOf.
4. Instantiate this variable using the MakeFluent function or the MakeFluentOf function for cFluent or cFluentOf types respectively.
5. Write your tests.

# Using Fluent VBA in non-Excel applications

The dist directory of the Fluent VBA project only contains one file. This is an Excel file of the .xlsm format that contains the various .bas and .cls files. The xlsm cannot be referenced in non-Excel application (e.g. in an Access accdb file.) In order to use Fluent VBA in such a project, you have to add the macros to a project yourself. This can be done easily by dragging and dropping the .bas and .cls files from the dist directory in the Fluent VBA project. In addition to that, you also need to make a reference to the Microsoft Excel Object Library. If you did those things, the file should be able to run most of the Fluent VBA project. I'm able to say this because I did this and was able to run most of the tests.

There are some bugs related to the [PrintToSheet method](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-Printing-object#printtosheet). I believe most of these objects are related to some bad practices on my part relating to using non-qualified global objects (e.g. Range instead of Workbook.Worksheet.Range). While that isn't an issue when using the code in Excel, it does present problems when using it in other projects (e.g. Access). There are some additional bugs which may not be related to that. But most of the issues should not be fixed. I still need to fix some additional issues related to conditional formatting, but I expect that to come soon. Once I've done that and finished additional testing, I will push the updated code.

In the future, it would be nice to have future versions of Fluent VBA have various Office files available for use in libraries. The main issue with this would be ensuring the files are updated once I make updates to the bas and cls files in the Excel file. I've read about procedures that can do importing and exporting of modules in VBA programmatically. So perhaps this will be something I will explore in the future. It will also not be an issue when development on the project completes. That is something that I expect to happen in the near future.