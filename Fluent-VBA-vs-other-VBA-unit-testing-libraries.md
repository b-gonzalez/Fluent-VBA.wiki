Fluent VBA has a few different advantages over other VBA unit testing libraries. I will list some of the advantages below:

* All of the class modules in Fluent VBA are PublicNotCreatable. This allows Fluent VBA code to be used in external projects.

* Being used in external projects is only possible if the file that contains the class modules is the same as the application trying to reference a file. E.g. an Excel file cannot be used as a reference in an Access project. Fluent VBA ships with files for four of the five main Office applications: Excel, Access, PowerPoint and Word. The only one it does not include is Outlook. So you can reference all of these files directly in whatever application you choose without needing to build the file yourself. If you would _like_ to build the file yourself from the source files, that is an option as well. Future updates will simplify this process for the desired Office file using PowerShell.

* Fluent VBA is the only unit testing library that provides two similar (but different) testing APIs. All of Fluent VBA's ~180 tests that it uses to test itself utilize both APIs.

* Fluent VBA does not need to be installed. This could be an issue if you're working in an environment where the installation of third party programs is not possible.

* Fluent VBA is the only fluent unit testing library available for writing unit tests in VBA.