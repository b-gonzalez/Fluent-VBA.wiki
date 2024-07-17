# Getting started

You can get started by downloading the most recent release on the main page. The release will have Fluent VBA packaged in four Office files: Excel, Word, PowerPoint, and Access. Use whatever file is most appropriate for the application you intend to work with.

You can see various examples of how to use Fluent VBA in the A Tour of Fluent VBA section [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/A-Tour-of-Fluent-VBA).

## Creating the distribution files from the source code

You can also create these files individually yourself with PowerShell using the functions in the functions.ps1 file in the Scripts folder. To create the four office files like the release does, you can use the Create Office Files.ps1 file. This file is used by Fluent VBA to create the Office applications in the release.

**Note:** If you use the distribution file, the source files may be blocked from the project due to the files being untrusted. To fix this, you can right click on the file and select properties. On the general tab, there will be a security section towards the very bottom. Check the unblock box towards the right hand side in the security section.

Once you have the file open, the easiest way to get started with Fluent VBA is to create a new instance of the cFluent of cFluentOf objects like I show in the homepage. You can look at the tests in mTests.bas to get an idea of the different methods and objects in the Fluent VBA API. You can also read the documentation on GitHub

## cFluent and cFluentOf classes

To see more about the difference between cFluent and cFluentOf objects, you can see more details [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/cFluent-and-cFluentOf-classes)

## Fluent VBA tests

Since Fluent VBA is a unit testing library, it can be used (and is used) to test itself. Fluent VBA incorporates over 1,500 of tests to do this. To see more about the various types of tests that can be written using Fluent VBA, you can see more details [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/Testing-notes)

## Fluent VBA in external projects

To see more about using Fluent VBA in external projects, you can see more details [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/External-projects-and-distribution-files)