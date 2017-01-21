# Getting Started with Visio and C#


###Introduction

It's useful to understand some how some tasks are done in Visio directly using the automation - withoutusing the VisioAutomation library. 


### Hello World in C# (VS2010)

First add a reference to the Visio Primary Interop Assembly:
* In the Solution Explorer, right click on References, select Add Reference
* The Add Reference dialog will launch
* In the .NET Tab select Microsoft.Office.Interop.Visio
* Click OK

   using System;
    using System.Collections.Generic;
    using System.Linq;
    using System.Text;

    using IVisio = Microsoft.Office.Interop.Visio;
    namespace Visio2007AutomationHelloWorldCSharp
    {
        class Program
        {
            static void Main(string[] args)
            {
                var visapp = new IVisio.Application();
                var doc = visapp.Documents.Add("");
                var page = visapp.ActivePage;
                var shape = page.DrawRectangle(1, 1, 5, 4);
                shape.Text = "Hello World";
            }
        }
    }


    Add a new empty doc
    var doc = app.Documents.Add( “” );


### High-Performance ShapeSheet operations: GetFormulas, GetResults, SetFormulas, SetResults Page.SetResults

	 public static void Page_SetResults(IVisio.Document doc)
	    {
	        var pages = doc.Pages;
	        var page = pages.Add();
	        page.NameU = "PSR";
	
	        var shape = page.DrawRectangle(1, 1, 4, 3);
	        shape.get_CellsU("Width").Formula = "=(1.0+2.5)";
	        shape.get_CellsU("Height").Formula = "=(0.0+1.5)";
	
	        // BUILD UP THE REQUEST
	        short flags = 0;
	        var items = new[]
	        {
	            new {   shapeid = (short) shape.ID,
	                    section = (short) IVisio.VisSectionIndices.visSectionObject, 
	                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
	                    cell    = (short) IVisio.VisCellIndices.visXFormWidth,
	                    result = 8.0 ,
	                    unitcode = (short) IVisio.VisUnitCodes.visNoCast },    
	
	            new {   shapeid = (short) shape.ID,
	                    section = (short) IVisio.VisSectionIndices.visSectionObject, 
	                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
	                    cell    = (short) IVisio.VisCellIndices.visXFormHeight,
	                    result = 1.0 ,
	                    unitcode = (short) IVisio.VisUnitCodes.visNoCast }
	        };
	
	        // MAP THE REQUEST TO THE STRUCTURES VISIO EXPECTS
	        short[] SID_SRCStream = new short[items.Length * 4];
	        object[] results_objects = new object[items.Length];
	        object[] unitcodes = new object[items.Length];
	        for (int i = 0; i < items.Length; i++)
	        {
	            SID_SRCStream[i * 4 + 0] = items[i].shapeid;
	            SID_SRCStream[i * 4 + 1] = items[i].section;
	            SID_SRCStream[i * 4 + 2] = items[i].row;
	            SID_SRCStream[i * 4 + 3] = items[i].cell;
	            results_objects[i] = items[i].result;
	            unitcodes[i] = items[i].unitcode;
	        }
	
	        // EXECUTE THE REQUEST
	        short flags = (short)(IVisio.VisGetSetArgs.visSetBlastGuards | IVisio.VisGetSetArgs.visSetUniversalSyntax);
	        int count = shape.SetFormulas(SRCStream, formulas_objects, flags);
	
	        // DISPLAY THE INFORMATION
	        shape.Text = "SetFormulas";
	
	    }
	


### Shape.SetResults

    public static void Shape_SetResults(IVisio.Document doc)
    {
        var pages = doc.Pages;
        var page = pages.Add();
        page.NameU = "SSR";

        var shape = page.DrawRectangle(1, 1, 4, 3);
        shape.get_CellsU("Width").Formula = "=(1.0+2.5)";
        shape.get_CellsU("Height").Formula = "=(0.0+1.5)";

        // BUILD UP THE REQUEST
        short flags = 0;
        var items = new[]
        {
            new {   section = (short) IVisio.VisSectionIndices.visSectionObject, 
                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
                    cell    = (short) IVisio.VisCellIndices.visXFormWidth,
                    result = 8.0 ,
                    unitcode = (short) IVisio.VisUnitCodes.visNoCast },                                
            
			new {   section = (short) IVisio.VisSectionIndices.visSectionObject,
                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
                    cell    = (short) IVisio.VisCellIndices.visXFormHeight,
                    result = 1.0 ,
                    unitcode = (short) IVisio.VisUnitCodes.visNoCast }
        };

        // MAP THE REQUEST TO THE STRUCTURES VISIO EXPECTS
        short[] SRCStream = new short[items.Length * 3];
        object[] results_objects = new object[items.Length];
        object[] unitcodes = new object[items.Length];
        for (int i = 0; i < items.Length; i++)
        {
            SRCStream[i * 3 + 0] = items[i].section;
            SRCStream[i * 3 + 1] = items[i].row;
            SRCStream[i * 3 + 2] = items[i].cell;
            results_objects[i] = items[i].result;
            unitcodes[i] = items[i].unitcode;
        }

		// EXECUTE THE REQUEST
        short flags = 0;
        int count = shape.SetResults(SRCStream, unitcodes, results_objects, flags);

        // DISPLAY THE INFORMATION
		shape.Text = "SetResults";
	}
    }


### Page.SetFormulas
   
	public static void Page_SetFormulas(IVisio.Document doc)
    {
        var pages = doc.Pages;
        var page = pages.Add();
        page.NameU = "PSF";

        var shape = page.DrawRectangle(1, 1, 4, 3);
        shape.get_CellsU("Width").Formula = "=(1.0+2.5)";
        shape.get_CellsU("Height").Formula = "=(0.0+1.5)";

        // BUILD UP THE REQUEST
        short flags = (short)(IVisio.VisGetSetArgs.visSetBlastGuards 
                            | IVisio.VisGetSetArgs.visSetUniversalSyntax);
        var items = new[]
        {
            new {   shapeid = (short) shape.ID,
                    section = (short) IVisio.VisSectionIndices.visSectionObject, 
                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
                    cell    = (short) IVisio.VisCellIndices.visXFormWidth,
                    formula = "1.3" },        

            new {   shapeid = (short) shape.ID,
                    section = (short) IVisio.VisSectionIndices.visSectionObject, 
                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
                    cell    = (short) IVisio.VisCellIndices.visXFormHeight,
                    formula = "7.71" }
        };

        // MAP THE REQUEST TO THE STRUCTURES VISIO EXPECTS
        short[] SID_SRCStream = new short[items.Length * 4];
        object[] formulas_objects = new object[items.Length];
        for (int i = 0; i < items.Length; i++)
        {
            SID_SRCStream[i * 4 + 0] = items[i].shapeid;
            SID_SRCStream[i * 4 + 1] = items[i].section;
            SID_SRCStream[i * 4 + 2] = items[i].row;
            SID_SRCStream[i * 4 + 3] = items[i].cell;
            formulas_objects[i] = items[i].formula;
        }

        // EXECUTE THE REQUEST
        short flags = (short)(IVisio.VisGetSetArgs.visSetBlastGuards | IVisio.VisGetSetArgs.visSetUniversalSyntax);
        int count = page.SetFormulas(SID_SRCStream, formulas_objects, flags);

        // DISPLAY THE INFORMATION
        shape.Text = "SetFormulas";
    }



### Shape.SetFormulas


    public static void Shape_SetFormulas(IVisio.Document doc)
    {
        var pages = doc.Pages;
        var page = pages.Add();
        page.NameU = "SSF";

        var shape = page.DrawRectangle(1, 1, 4, 3);
        shape.get_CellsU("Width").Formula = "=(1.0+2.5)";
        shape.get_CellsU("Height").Formula = "=(0.0+1.5)";

        // BUILD UP THE REQUEST
        short flags = (short)(IVisio.VisGetSetArgs.visSetBlastGuards 
                            | IVisio.VisGetSetArgs.visSetUniversalSyntax);
        var items = new[]
        {
            new {   section = (short) IVisio.VisSectionIndices.visSectionObject, 
                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
                    cell    = (short) IVisio.VisCellIndices.visXFormWidth,
                    formula = "1.3" },  

            new {   section = (short) IVisio.VisSectionIndices.visSectionObject, 
                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
                    cell    = (short) IVisio.VisCellIndices.visXFormHeight,
                    formula = "7.71" }
        };

        // MAP THE REQUEST TO THE STRUCTURES VISIO EXPECTS
        short[] SRCStream = new short[items.Length * 3];
        object[] formulas_objects = new object[items.Length];
        for (int i = 0; i < items.Length; i++)
        {
            SRCStream[i * 3 + 0] = items[i].section;
            SRCStream[i * 3 + 1] = items[i].row;
            SRCStream[i * 3 + 2] = items[i].cell;
            formulas_objects[i] = items[i].formula;
        }

        // EXECUTE THE REQUEST
        short flags = (short)(IVisio.VisGetSetArgs.visSetBlastGuards | IVisio.VisGetSetArgs.visSetUniversalSyntax);
        int count = shape.SetFormulas(SRCStream, formulas_objects, flags);

        // DISPLAY THE INFORMATION
        shape.Text = "SetFormulas";
    }



### Page.GetResults

    public static void Page_GetResults(IVisio.Document doc)
    {
        var pages = doc.Pages;
        var page = pages.Add();
        page.NameU = "PGR";

        var shape = page.DrawRectangle(1, 1, 4, 3);
        shape.get_CellsU("Width").Formula = "=(1.0+2.5)";
        shape.get_CellsU("Height").Formula = "=(0.0+1.5)";

        // BUILD UP THE REQUEST
        var flags = (short)IVisio.VisGetSetArgs.visGetFloats;
        var items = new[]
        {
            new {   shapeid = (short) shape.ID,
                    section = (short) IVisio.VisSectionIndices.visSectionObject, 
                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
                    cell    = (short) IVisio.VisCellIndices.visXFormWidth,
                    unitcode= (short) IVisio.VisUnitCodes.visNoCast },
            
            new {   shapeid = (short) shape.ID,
                    section = (short) IVisio.VisSectionIndices.visSectionObject, 
                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
                    cell    = (short) IVisio.VisCellIndices.visXFormHeight,
                    unitcode= (short) IVisio.VisUnitCodes.visNoCast }
        };

        // MAP THE REQUEST TO THE STRUCTURES VISIO EXPECTS
        short[] SID_SRCStream = new short[items.Length * 4];
        object[] unitcodes = new object[items.Length];
        for (int i = 0; i < items.Length; i++)
        {
            SID_SRCStream[i * 4 + 0] = items[i].shapeid;
            SID_SRCStream[i * 4 + 1] = items[i].section;
            SID_SRCStream[i * 4 + 2] = items[i].row;
            SID_SRCStream[i * 4 + 3] = items[i].cell;
            unitcodes[i] = items[i].unitcode;
        }

        // EXECUTE THE REQUEST
        var flags = (short)IVisio.VisGetSetArgs.visGetFloats;
        System.Array results_sa;
        page.GetResults(SID_SRCStream, flags, unitcodes, out results_sa);

        // MAP OUTPUT BACK TO SOMETHING USEFUL 
        var results_doubles = new double[results_sa.Length];
        results_sa.CopyTo(results_doubles, 0);

        // DISPLAY THE INFORMATION
        shape.Text = string.Format("Results={0},{1}", results_doubles[0], results_doubles[1]);

    }


### Shape.GetResults

    public static void Shape_GetResults(IVisio.Document doc)
    {
        var pages = doc.Pages;
        var page = pages.Add();
        page.NameU = "SGR";

        var shape = page.DrawRectangle(1, 1, 4, 3);
        shape.get_CellsU("Width").Formula = "=(1.0+2.5)";
        shape.get_CellsU("Height").Formula = "=(0.0+1.5)";

        // BUILD UP THE REQUEST
        short flags = (short)IVisio.VisGetSetArgs.visGetFloats;
        var items = new[]
        {
            new {   section = (short) IVisio.VisSectionIndices.visSectionObject, 
                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
                    cell    = (short) IVisio.VisCellIndices.visXFormWidth,
                    unitcode= (short) IVisio.VisUnitCodes.visNoCast},
            
            new {   section = (short) IVisio.VisSectionIndices.visSectionObject, 
                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
                    cell    = (short) IVisio.VisCellIndices.visXFormHeight,
                    unitcode= (short) IVisio.VisUnitCodes.visNoCast}
        };

        // MAP THE REQUEST TO THE STRUCTURES VISIO EXPECTS
        short[] SRCStream = new short[items.Length * 3];
        object[] unitcodes = new object[items.Length];
        for (int i = 0; i < items.Length; i++)
        {
            SRCStream[i * 3 + 0] = items[i].section;
            SRCStream[i * 3 + 1] = items[i].row;
            SRCStream[i * 3 + 2] = items[i].cell;
            unitcodes[i] = items[i].unitcode;
        }

        // EXECUTE THE REQUEST
        short flags = (short)IVisio.VisGetSetArgs.visGetFloats;
        System.Array results_sa;
        shape.GetResults(SRCStream, flags, unitcodes, out results_sa);

        // MAP OUTPUT BACK TO SOMETHING USEFUL 
        var results_doubles = new double[results_sa.Length];
        results_sa.CopyTo(results_doubles, 0);

        // DISPLAY THE INFORMATION
        shape.Text = string.Format("Results={0},{1}", results_doubles[0], results_doubles[1]);
  
  }

### Page.GetFormulas

        var pages = doc.Pages;
        var page = pages.Add();
        page.NameU = "PGF";

        var shape = page.DrawRectangle(1, 1, 4, 3);
        shape.get_CellsU("Width").Formula = "=(1.0+2.5)";
        shape.get_CellsU("Height").Formula = "=(0.0+1.5)";

        // BUILD UP THE REQUEST
        var items = new[]
        {
            new {   shapeid = (short) shape.ID,
                    section = (short) IVisio.VisSectionIndices.visSectionObject, 
                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
                    cell    = (short) IVisio.VisCellIndices.visXFormWidth },
            
            new {   shapeid = (short) shape.ID,
                    section = (short) IVisio.VisSectionIndices.visSectionObject, 
                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
                    cell    = (short) IVisio.VisCellIndices.visXFormHeight }
        };

        // MAP THE REQUEST TO THE STRUCTURES VISIO EXPECTS
        short[] SID_SRCStream = new short[items.Length * 4];
        for (int i = 0; i < items.Length; i++)
        {
            SID_SRCStream[i * 4 + 0] = items[i].shapeid;
            SID_SRCStream[i * 4 + 1] = items[i].section;
            SID_SRCStream[i * 4 + 2] = items[i].row;
            SID_SRCStream[i * 4 + 3] = items[i].cell;
        }

        // EXECUTE THE REQUEST
        System.Array formulas_sa;
        page.GetFormulasU(SID_SRCStream, out formulas_sa);

        // MAP OUTPUT BACK TO SOMETHING USEFUL 
        string [] formulas = new string[formulas_sa.Length];
        formulas_sa.CopyTo(formulas, 0);

        // DISPLAY THE INFORMATION
        shape.Text = string.Format("Formulas={0},{1}", formulas[0], formulas[1]);

### Shape.GetFormulas

    public static void Shape_GetFormulas(IVisio.Document doc)
    {
        var pages = doc.Pages;
        var page = pages.Add();
        page.NameU = "SGF";

        var shape = page.DrawRectangle(1, 1, 4, 3);
        shape.get_CellsU("Width").Formula = "=(1.0+2.5)";
        shape.get_CellsU("Height").Formula = "=(0.0+1.5)";

        // BUILD UP THE REQUEST
        var items = new[]
        {
            new {   section = (short) IVisio.VisSectionIndices.visSectionObject, 
                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
                    cell    = (short) IVisio.VisCellIndices.visXFormWidth },
            
            new {   section = (short) IVisio.VisSectionIndices.visSectionObject, 
                    row     = (short) IVisio.VisRowIndices.visRowXFormOut, 
                    cell    = (short) IVisio.VisCellIndices.visXFormHeight }
        };

        // MAP THE REQUEST TO THE STRUCTURES VISIO EXPECTS
        short[] SRCStream = new short[items.Length * 3];
        for (int i = 0; i < items.Length; i++)
        {
            SRCStream[i * 3 + 0] = items[i].section;
            SRCStream[i * 3 + 1] = items[i].row;
            SRCStream[i * 3 + 2] = items[i].cell;
        }

        // EXECUTE THE REQUEST
        System.Array formulas_sa;
        shape.GetFormulasU(SRCStream, out formulas_sa);

        // MAP OUTPUT BACK TO SOMETHING USEFUL 
        var formulas = new string[formulas_sa.Length];
        formulas_sa.CopyTo(formulas, 0);

        // DISPLAY THE INFORMATION
        shape.Text = string.Format("Formulas={0},{1}", formulas[0], formulas[1]);
    }



## Stencils and Masters

### Loading a Stencil

	short stencilflags = (short)IVisio.VisOpenSaveArgs.visOpenRO | (short)IVisio.VisOpenSaveArgs.visOpenDocked; 
	var stencildoc = visapp.Documents.OpenEx(“basic_u.vss”, stencilflags); 



### Dropping a Single Shape
	var rectangle = stencildoc.Masters["Rectangle" ]; 
	var shape = page.Drop(rectangle, 1.0, 2.0 ); 



### Dropping Multiple Shapes
	var rectangle = stencildoc.Masters[ "Rectangle"]; 
	var masters = new object[] { rectangle }; 
	var xys = new double[] { 1.0, 2.0}; 
	System.Array out_ids_sa; 
	page.DropManyU(masters, xys, out out_ids_sa); 
	short[] out_ids = (short[]) out_ids_sa; 





### Getting a Cell by Name

	// C# Visual Studio 2010
	var cell = shape.CellsU[ "Char.Style" ] 


## Advanced Notes

# getting the Microsoft.Office.Interop.Visio.dll assembly from the GAC

* Launch CMD
* Run this command
    SUBST x: C:\Windows\assembly
* CD to the location of the Assembly
    CD X:\GAC_MSIL\Microsoft.Office.Interop.Visio\14.0.0.0__71e9bce111e9429c
* Copy Microsoft.Office.Interop.Visio.dll from that folder somewhere else 

