Fluent VBA has a few different advantages over other VBA unit testing frameworks. I will list some of the advantages below:

All of the class modules in Fluent VBA are PublicNotCreatable. This allows them to be used in external projects.

Being used in external projects is only possible if the file that contains the class modules is the same as the application trying to reference a file. E.g. an Excel file cannot be used as a reference in an Access project. However, Fluent VBA also ships with files for four of the five main Office applications: Excel, Access, PowerPoint and Word. The only one it does not include is Outlook. So you can reference all of these files directly in whatever application you choose without needing to build the file yourself.

Fluent VBA does not need to be installed. This could be an issue if you're working in an environment where the installation of third party programs is not possible. Fluent VBA _does_ require git to download all of the files in the project however. This can be fixed by adding releases later.

Fluent VBA is the only fluent unit testing framework available for writing unit tests in VBA.