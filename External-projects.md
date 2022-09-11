# Using Fluent VBA in an external Excel project

All of the class modules in Fluent VBA are PublicNotCreatable. So the project can be used as a reference in other projects. If you plan on doing this I'd recommend doing the following:

1. Create a testing file that will reference the Fluent VBA workbook and the file containing the code to be tested
2. In the VBA project's references for the testing file, reference both the Fluent VBA workbook and the file containing the code to be tested.
3. Create a testing procedure that has a variable that has the type of cFluent or cFluentOf.
4. Instantiate this variable using the MakeFluent function or the MakeFluentOf function for cFluent or cFluentOf types respectively.
5. Write your tests.

# Using Fluent VBA in non-Excel applications

The dist directory of the Fluent VBA project only contains one file. This is an Excel file of the .xlsm format that contains the various .bas and .cls files. The xlsm cannot be referenced in non-Excel application (e.g. in an Access accdb file.) In order to use Fluent VBA in such a project, you have to add the macros to a project yourself. This can be done easily by dragging and dropping the .bas and .cls files from the dist directory in the Fluent VBA project. In addition to that, you also need to make a reference to the Microsoft Excel Object Library. If you did those things, the file should be able to use the Fluent VBA project.

There were some bugs related to the [PrintToSheet](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-Printing-object#printtosheet) method that were throwing errors when called in non-Excel applications (e.g. Access). I used some macro generated code to add things like conditional formatting related to using icon sets. This procedure seemed to be causing the bugs. After applying some refactors and moving certain procedure calls to a different section, these bugs now appear to be fixed. I've only tested the changes in Access but it appears to run correctly without error. It does come with a performance penalty compared to running natively within Excel however. In the future, I may look into places where performance can be optimized.

It would be nice to have future versions of Fluent VBA have various Office files available for use in libraries. The main issue with this would be ensuring the files are updated once I make updates to the bas and cls files in the Excel file. I've read about procedures that can do importing and exporting of modules in VBA programmatically (e.g. using PowerShell.) So perhaps this will be something I will explore in the future.