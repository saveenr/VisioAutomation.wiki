# Working with the ShapeSheet 

### Identifying Cells
You probably know that Visio has two ways of identifying a cell. 

* Cells are identified by names - like "FillForegnd"
* Cells are also identified by a triple of indices - (a section index, a row index, and a cell index) - ... or (s,r,c)for short

These (s,r,c) values are used a lot when you need to work with the visio ShapeSheet. They are so often passed around together that VisioAutomation contains a special struct called SRC to store them.
The full name of the struct is VisioAutomation.ShapeSheet.SRC and in this documentation they will always be referred to as the SRC or (s,r,c) value

let's create a struct from some literal numbers

	using VA=VisioAutomation;
	
	var src_0 = new VA.ShapeSheet.SRC(0,0,0);
	var src_1 = new VA.ShapeSheet.SRC((short) 0,(short) 0,(short) 0);

But, what about a SRC to points to something useful like the fill foreground color? Simple enough ...

	using SEC=Microsoft.Office.Interop.Visio.VisSectionIndices;
	using ROW= Microsoft.Office.Interop.Visio.VisRowIndices;
	using CEL= Microsoft.Office.Interop.Visio.VisCellIndices;
	using VA=VisioAutomation;
	
	var fg_src = VA.ShapeSheet.SRC(SEC.visSectionObject, ROW.visRowFill, CEL.visFillForegnd);

That can be a lot to remember. The good news is VisioAutomation comes with a class that has predefined values for many of these (s,r,c) values for cells.

Look at the static class called VisioAutomation.ShapeSheet.SRCConstans there are hundreds of cells identified there. Here are some commonly used ones:

	Char_Color 
	Char_Font 
	Char_Size 
	FillForegnd 
	FillForegndTrans 
	FillPattern 
	FillBkgnd 
	FillBkgndTrans 
	LinePattern 
	LineWeight 
	LineColor 
	Height 
	Width 
	PinX 
	PinY 

so to get the (s,r,c) value for FillPattern we just need to write this


	using VA=VisioAutomation;
	
	var filpat_src = VA.ShapeSheet.SRCConstants.FillPattern;


### Immutability
SRC values are immutable structs. Once created their value cannot be changed

Dealing with the same cell in Multiple rows
Often you may have a (s,r,c) value , and you need almost the same cell, but for a different row.
use the SRC.ForRow method to construct a new (s,r,c) value from an existing one
var cc_src_row0 = VA.ShapeSheet.SRCConstants.Char_Color;
var cc_src_row1_b = cc_src_row0.ForRow(1);

Converting between cell names and (s,r,c) values
Suppose you have a cell name stored as a string - "PinX" for example - and now you need to get the (s,r,c) value. 
There are a static methods that will provide the conversion for you for many common cell that are referred to by names. 
The first is ShapeSheetHelper.GetSRCFromName
var pinx_src = VA.ShapeSheet.ShapeSheetHelper.GetSRCFromName("PinX");

If the cell name is not one the method handles, then an exception will be thrown. So, as an alternative you can try the ShapeSheetHelperTryGetSRCFromName which returns a nullbable SRC value;

	var pinx_src = VA.ShapeSheet.ShapeSheetHelper.TryGetSRCFromName("PinX");
	if (pinx_src.HasValue)
	{
	    // do nothing
	}

Converting between (s,r,c) values and cell names
There's no helper method in the library that will do this. It will be considered for a future version.



### Querying the ShapeSheet

A ShapeSheet Query is a high-performance way of retrieving data from shapes.

You can retrieve:
* Formulas
* Results
* Formulas and Results simultaneously

You can query
* A single shape
* Multiple shapes on a page

There are two kinds of queries:
* A CellQuery - used for retrieving specifically identified cells
* A SectionQuery - an optimized way of retrieving all the cells across multiple rows

### Building a query
Queries are simple objects. Create one, identify which cells you want by adding a column for each cell. And then ask the query to get formulas, results, or both. The query will return a Table object with one or more rows.

### Examples

Getting a formula from a single cell from a shape

	var query = new VA.ShapeSheet.Query.CellQuery();
	var col_fg = query.AddColumn(src_fg);
	var formulas = query.GetFormulas(shape);


formulas will be Table object - with one column and with one row

To get the retrieved value


	string f_fg = formulas[0,0]
	string f_fg = formulas[0,col_fg]


Getting a formula from multiple cells from a shape


	var query = new VA.ShapeSheet.Query.CellQuery();
	var col_fg = query.AddColumn(src_fg);
	var col_bg = query.AddColumn(src_bg);
	var col_filpat = query.AddColumn(src_filpat);
	var formulas = query.GetFormulas(shape);


You can retrieve the values like this

	string f_fg = formulas[0,col_fg]
	string f_bg = formulas[0,col_bg]
	string f_filpat = formulas[0,col_filpat]

### Returning Results from a single shape

Now let's learn how to return results. 

The first thing you should realize is that you can specify what datatype to return the results in. Your choices are double, bool, intm string. To specify the type you will use a generic parameter on the GetResults() method.


	double [] results_double = query.GetResults<double>(shape);
	int [] results_int = query.GetResults<int>(shape);
	int [] results_bool = query.GetResults<bool>(shape);
	string [] results_string = query.GetResults<string>(shape);


### A Note about grouping

You'll notice that tables that come back from these queries always have groups. Their usage will not be clear until later, but the intention is that the groups identify which rows in the table belong to which shape.

When perfoming a CellQuery on a single shape, there is only ever one group that identifies exactly one row.

More on this later

Querying a Section on a single Shape

Imagine you want to query all the cells in a specific section. For example maybe you want to find all the character formatting cells. A section query makes it easy to query cell. The because all the rows will be fetched we only need to know the section index and the cell indices.


	var query = new VA.ShapeSheet.Query.SectionQuery((short)IVisio.VisSectionIndices.visSectionProp);
	var query.AddColumn(VA.ShapeSheet.SRCConstants.Char_Color.Cell);
	var formulas = query.GetFormulas(shape1);
	


The returned table contains more than one row. But it contains exactly one group - each group is mapped to a specific shape - that contains all the rows.

NOTE: A group could contain zero rows because some sections may not exist on the shape or that section may contain no rows

Retieving cells from multiple shapes
You know how to get shapesheet data from a single shape. What about multiple shapes? The process is very similar: construct the same query but instead of asking the query to run against a specific shape, you identify the page that contains all the shapes and provide the shapeids for those shapes.


	var query = new VA.ShapeSheet.Query.CellQuery();
	var col_fg = query.AddColumn(src_fg);
	var col_bg = query.AddColumn(src_bg);
	var shapeids = new int { shape1.ID, shape2.ID }
	var formulas = query.GetFormulas(page, shapeids);


Now the formulas table that is returned will have exactly two rows and twoc olumns. It will also have two groups. Each group identifies one row.

What if we wanted the all character colors for each shape?

	
	var query = new VA.ShapeSheet.Query.SectionQuery((short)IVisio.VisSectionIndices.visSectionProp);
	var query.AddColumn(VA.ShapeSheet.SRCConstants.Char_Color.Cell);
	var shapeids = new[] { s1.ID, s2.ID, s3.ID, s4.ID };
	var formulas = query.GetFormulas(page1, shapeids);

The formulas table will have multiple rows, but will have exactly two groups. Each group will contain 1 or more rows.

## ShapeSheet update

### Introduction
A ShapeSheet update allows you to efficiently modify the the contents (formulas, results, or both) of a shapesheet.

###Getting Started
Imagine we want to set the pinx of a shape. To start we'll use the slow way

	var pinx_cell = shape.Cells["Pinx"];
	pinx_cell.FormulaU = "5.0";

Updating a single cell on a single shape
Now let's map this to an update structure. Because this update occurs to a single specific shape we use the SRCUpdate class

	var update = new VA.ShapeSheet.Update.SRCUpdate();
	update.SetFormula(VA.ShapeSheet.SRCConstants.PinX, "5.0");
	update.Execute(shape1);


The SetFormula method will automatically convert integers and doubles to the correct string form, so the example below is also valid

	var update = new VA.ShapeSheet.Update.SRCUpdate();
	update.SetFormula(VA.ShapeSheet.SRCConstants.PinX, 5.0);
	update.Execute(shape1);


And of course to set multiple cells is simple...

The SRCUpdate.SetFormula method will automatically convert integers and doubles to the correct string form, so the example below is also valid

	var update = new VA.ShapeSheet.Update.SRCUpdate();
	update.SetFormula(VA.ShapeSheet.SRCConstants.PinX, 5.0);
	update.SetFormula(VA.ShapeSheet.SRCConstants.PinY, 3.5);
	update.Execute(shape1);


You can set the Results of a cell also


	var update = new VA.ShapeSheet.Update.SRCUpdate();
	update.SetResult(VA.ShapeSheet.SRCConstants.PinX, 5.0, IVisio.VisUnitCodes.visNoCast);
	update.Execute(shape1);


If you mix both formulas and results in an update, the results will be set first and then the formulas will be set

Setting multiple cells for multiple shapes
This is simple. First we need to identify the shapes by their ID. And then we use the SIDSRCUpdate object and execute the update against a page that contains the object.


	var update = new VA.ShapeSheet.Update.SIDSRCUpdate();
	update.SetFormula(shape1.ID16, src_pinx, 0.5);
	update.SetFormula(shape1.ID16, src_piny, 0.5);
	update.SetFormula(shape2.ID16, src_pinx, 1.5);
	update.SetFormula(shape2.ID16, src_piny, 1.5);
	update.SetFormula(shape3.ID16, src_pinx, 2.5);
	update.SetFormula(shape3.ID16, src_piny, 2.5);
	update.Execute(page1);
