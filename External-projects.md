# Using Fluent VBA in an external Excel project

All of the class modules in Fluent VBA are PublicNotCreatable. So the project can be used as a reference in other projects. If you plan on doing this I'd recommend doing the following:

1. Create a testing file that will reference the Fluent VBA workbook and the file containing the code to be tested
2. In the VBA project's references for the testing file, reference both the Fluent VBA workbook and the file containing the code to be tested.
3. Create a testing procedure that has a variable that has the type of cFluent or cFluentOf.
4. Instantiate this variable using the MakeFluent function or the MakeFluentOf function for cFluent or cFluentOf types respectively.
5. Write your tests.

# Using Fluent VBA in non-Excel applications

The Distribution directory of the Fluent VBA project only contains one file. This is an Excel file of the .xlsm format that contains the various .bas and .cls files. The xlsm cannot be referenced in non-Excel application (e.g. in an Access accdb file.) In order to use Fluent VBA in such a project, you have to add the macros to a project yourself. This can be done easily by dragging and dropping the .bas and .cls files from the Distribution directory in the Fluent VBA project. In addition to that, you also need to make a reference to the Microsoft Excel Object Library. If you did those things, the file should be able to use the Fluent VBA project. I've tested this so far in Access, Outlook, Word, and PowerPoint. All of them look like they work so far.

Ensuring that Fluent VBA worked in other Office applications wasn't a smooth process. There were some bugs related to the [PrintToSheet](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-Printing-object#printtosheet) method that were throwing errors when called in non-Excel applications (e.g. Access). In addition to that, there were other bugs related to not fully qualifying references (e.g. using Range instead of Excel.Range) due to overlapping namespaces in host applications. (e.g. Apparently Microsoft Word also has a Range object.) There were also some additional bugs that weren't throwing errors in Excel but were in other applications. Most of these bugs should now all be fixed. I'm running into some potential bugs when I run the code in Microsoft Word. But I think that this is due to bugs within Rubberduck VBA than within Fluent VBA itself.

PrintToSheet may run somewhat slowly outside of Excel applications than within it. This is probably mostly due to the Overhead of creating an instance of Excel. But it could also be due to certain algorithms within Fluent VBA. (e.g. setting cell color one cell at a time, using late binding on the dictionary object, and other factors.) Future versions will try to optimize some of these algorithms and design choices for best performance.

It would be nice to have future versions of Fluent VBA have various Office files available for use in libraries. The main issue with this would be ensuring the files are updated once I make updates to the bas and cls files in the Excel file. I've read about procedures that can do importing and exporting of modules in VBA programmatically (e.g. using PowerShell.) So perhaps this will be something I will explore in the future.