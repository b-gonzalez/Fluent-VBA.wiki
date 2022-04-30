You can get started in Fluent VBA in lots of different ways. I'll go through some of the options here

# Using the Fluent VBA project

You can create save-as the Fluent VBA workbook to create your own workbook with all of the files. Another alternative is to reference the Fluent VBA project as a reference. All the class modules within Fluent VBA are Public Not Creatable. The project also implements two methods, MakeFluent and MakeFluentOf, to instantiate cFluent and cFluentOf objects respectively.

Once you've decided how you want to use the Fluent VBA project, you can create an instance of one of the fluent objects.

# Difference between cFluent and cfluentOf objects

The main difference between cFluent and cFluentOf objects is how the test value is provided.

cFluent objects have an explicit testValue property in its public interface. An example of that may look like this:

`dim Fluent as cFluent`

`set Fluent = new cFluent`

`Fluent.TestValue = 5`

cFluentOf objects use a .Of() method to provide the test value in its public interface.

`dim FluentOf as cFluentOf`

`set FluentOf = new cFluentOf`

`Fluent.Of(5)`

The difference is mostly related to flexibility and style of how the tests can be written. If one of the methods feels more natural to you than another, feel free to use that style.

# The Meta property

Both cFluent and cFluentOf objects incorporate cMeta objects. The cMeta objects stores test related properties and methods. You can find a breakdown of the various settings in the cMeta object [here](https://github.com/b-gonzalez/Fluent-VBA/wiki/The-Meta-object).