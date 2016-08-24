Compiling VisioAutomation
=========================

### What You Need to Compile
-   Visio 2010
-   Visual Studio 2015

 

### Using the VisioAutomation Library in your projects

If you develop your own .NET assembly that uses the VisioAutomation library you
should be aware that both assemblies have to reference the same version of Visio
(in this case Visio 2010).

 

### Troubleshooting Compilation Problems with Visio Power Tools

Visio Power Tools: “error MSB3326: Cannot import the following key file” You may
encounter a problem with this error

    C:\Windows\Microsoft.NET\Framework\v4.0.30319\Microsoft.Common.targets(1970,9): 
    error MSB3326: Cannot import the following key file: . The key file may be 
    password protected. To correct this, try to import the certificate again or 
    import the certificate manually into the current user’s personal certificate store.

    C:\Windows\Microsoft.NET\Framework\v4.0.30319\Microsoft.Common.targets(1970,9): 
    error MSB3321: Importing key file "VisioPowerToolsTemporaryKey10Year.pfx" 
    was canceled.

 

This error happens one some developer workstations and not on others due to VSTO
requiring a key.

 

There are **two options **that may help

 

### Option 1 

In windows explorer try right clicking on the PFX file and importing the
file called “VisioPowerTools\_TemporaryKey\_10Year.pfx”. The file is found
in the Visio Power Tools Source files.

When importing, you will be asked for a password just use "password”

### Option 2 

Edit the project properties for VisioPowerTools under the "Signing" tab
click "create a new test certificate"
