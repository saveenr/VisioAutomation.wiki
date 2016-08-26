# Basic Usage with a single shape

### Setting a custom property and getting the custom properties on a shape	

            var page = doc.Pages.Add();
            var s1 = page.DrawRectangle(0, 0, 1, 1);
            var cp = new VisioAutomation.Shapes.CustomProperties.CustomPropertyCells();
            cp.Value = "Hello World";
            VisioAutomation.Shapes.CustomProperties.CustomPropertyHelper.Set(s1, "Propname", cp);

            // Retrieve all the Custom properties from a shape

            var props = VisioAutomation.Shapes.CustomProperties.CustomPropertyHelper.Get(s1);

            // Delete the property from the shape

            VisioAutomation.Shapes.CustomProperties.CustomPropertyHelper.Delete(s1, "Propname");


NOTES:
* CustomPropertyHelper.Get returns a dictionary. The keys of the dictionary are the custom property names, the values are CustomPropertyCells objects.
* The CustomPropertyCells Object holds the values for the custom properties:
    * Calendar
    * Format
    * Invisible
    * Label
    * LangId
    * Prompt
    * SortKey
    * Type
    * Value
    * Verify

### Retrieving the Custom Properties for a multiple shapes


       var page = doc.Pages.Add();
       var s1 = page.DrawRectangle(0, 0, 1, 1);
       var s2 = page.DrawRectangle(2, 2, 4, 4);

       var cp1 = new VisioAutomation.Shapes.CustomProperties.CustomPropertyCells();
       cp1.Value = "Hello";
       VisioAutomation.Shapes.CustomProperties.CustomPropertyHelper.Set(s1, "Propname", cp1);

       var cp2 = new VisioAutomation.Shapes.CustomProperties.CustomPropertyCells();
       cp2.Value = "World";
       VisioAutomation.Shapes.CustomProperties.CustomPropertyHelper.Set(s2, "Propname", cp2);

       var shapes = new[] {s1, s2};
       var props = VisioAutomation.Shapes.CustomProperties.CustomPropertyHelper.Get(page,shapes);


### Deleting a custom property


	VA.CustomProperties.CustomPropertyHelper.Delete (s1,"CP1");


### Finding out how many custom properties a shape has


	int count = VA.CustomProperties.CustomPropertyHelper.GetCount(s1);


### Getting the names of all the custom properties


	string [] names = VA.CustomProperties.CustomPropertyHelper.GetNames(s1);

