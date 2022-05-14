# Using Fluent VBA in an external project

All of the class modules in Fluent VBA are PublicNotCreatable. So the project can be used as a reference in other projects. If you plan on doing this I'd recommend doing the following:

1. Create a testing file that will reference the Fluent VBA workbook and the file containing the code to be tested
2. In the VBA projects references for the testing file, reference both the Fluent VBA workbook and the file containing the code to be tested.
3. Create a testing procedure that has a variable that has the type of IFluent or IFluentOf.
4. Instantiate this variable using the MakeFluent function or the MakeFluentOf function for IFluent or IFluentOf types respectively.
5. Write your tests.

# Using Fluent VBA in non-Excel applications

The dist directory of the Fluent VBA project only contains one file. This is an Excel file of the .xlsm format that contains the various bas and cls files. The xlsm cannot be referenced in non-Excel application (e.g. in an Access accdb file.) In order to use Fluent VBA in such a project, you have to add the macros to a project yourself. In addition to that, you also need to make a reference to the Microsoft Excel Object Library. If you did those things, the Access file would be able to run most of the Fluent VBA project. I'm able to say this because I did this and was able to run most of the tests.

There are some bugs related to the PrintToSheet method. Most of these bugs are related to private procedures called by PrintToSheet that enable conditional formatting rules. Most of these procedures use macro-recorded code and are not written efficiently. Investigation of these bugs is odd. If error handling is disabled on the procedures, the code can work as expected with some success. These bugs require further investigation.

In the future, it would be nice to have future versions of Fluent VBA have various Office files available for use in libraries. The main issue with this would be ensuring the files are updated once I make updates to the bas and cls files in the Excel file. I've read about procedures that can do importing and exporting of modules in VBA programmatically. So perhaps this will be something I will explore in the future.