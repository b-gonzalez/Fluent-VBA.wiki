A class containing properties and methods related to cleaning testing strings

## Properties

### CleanTestValueStr property

A Boolean property that indicates whether the test value should be cleaned. This is set to false by default.

### CleanTestInputStr property

A Boolean property that indicates whether the test input should be cleaned. This is set to false by default.

### CleanTestStrings property

A Boolean property that indicates whether the test value and test input should be cleaned. This is set to false by default.

### CleanStringDict property

A dictionary that contains the key-value pairs that are used to clean the strings.

## Methods

### AddToCleanStringDict

A sub that allows the user to add custom key-value pairs for cleaned strings. 

### CleanString

A function that allows the user to explicitly clean the strings. With this function, the user can do string cleaning explicitly. Most of the clean string functionality is done implicitly.