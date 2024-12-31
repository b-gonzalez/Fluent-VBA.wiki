## Introduction

Fluent VBA implements lots of different tests to test itself. Most of the testing code is in the mTests module with some additional testing code being in the zEvents class module. It currently integrates over 1,700 tests. You can see all of the tests that Fluent VBA uses to test itself [here](https://github.com/b-gonzalez/Fluent-VBA/blob/main/Source/mTests.bas)

**NOTE:** The tests that use ArrayLists require .NET Framework 3.5 to run. If it is not installed, VBA will throw an exception. If you do not have it installed, you can read about how to install it [here](https://stackoverflow.com/a/56430192/16864869)

## Testing structure

Fluent VBA has two similar but distinct testing objects: Fluent objects and FluentOf objects. Since there are two objects, both of these objects are used to test and validate each other. And both tests are linked to user-defined events that help test, cross-check, and validate the testing functionality of Fluent VBA.

## Equality tests

Most of the tests use the EqualTo() method to ensure that the correct result is returned. Because of this, I wrote a number of tests using the EqualTo() method is working correctly and returning the correct value it is expected to return.

These tests also use a For and two For-Each loops using Test objects to validate the expected results and various testing attributes.

## Documentation tests

The mTests module has a DocumentationTests sub that contains hundreds of tests. These tests document the various objects and methods in the API by using them in the tests. This is broken down into three types of documentation tests: positiveDocumentationTests, negativeDocumentationTests, nullDocumentationTests, and emptyDocumentationTests. The negativeDocumentationTests check the opposite of what the positiveDocumenationTests test for. A test that should evaluate to false may pass simply because the default data type of the boolean is false. Not because the test evaluates as it should for example. If there was some issue with the library and this happened in a positive test, it would be caught in the corresponding negative test. And vice versa. The nullDocumentationTests check to see that the testing methods are provided with valid inputs. And the emptyDocumentation tests check if the test was provided with a testing value.

These tests also use a For and two For-Each loops using Test objects to validate the expected results and various testing attributes.

## twinBASIC Tests

Some of the tests I've written don't work correctly in twinBASIC. Currently, twinBASIC is capable of correctly running +98% of the tests. For the remaining tests (most of which look like they're related to errors), they are or are not run based on a boolean value in mTests called G_TB_SKIP. This value should be set to true when the twinBASIC library is used if the tests are to be run.

## Misc. tests

Misc tests contains tests that don't fit with the testing structure that all of the other tests incorporate.