# VBIOLET: Mix Up Visual Basic and HTML!
The **VBIOLET Library** allows you to execute any **Visual Basic code** from pure **HTML Application (HTA) code**. By Visual Basic, we don't mean *VBScript* but real Visual Basic code, which has the ability to **utilize Win32 functions through [Platform Invoke services](https://learn.microsoft.com/en-us/dotnet/standard/native-interop/pinvoke)**. Actually, the library internally works by instantiating **the MS Office Power Point Application**, creating **VBA Macros** inside Power Point, and writing the given Visual Basic code into the Macros. So unfortunately, the library won't work without the user having MS Office Power Point installed.

The VBIOLET library consists of a single tiny file named `VBIOLET.htc`, which is available in this repository. To use the library in your HTAs, first you must download the `VBIOLET.htc` file from this repository and copy it to a directory together with your HTA file.

## Importing the Library
The first step is to declare a namespace named `Office` and import the library into that namespace. The `Office` namespace can be declared by setting the `xmlns` attribute in the `<html>` element (the root element of your HTA), as follows:

```html
<html xmlns:Office>
```

Then the `VBIOLET.htc` library must be imported into the `Office` namespace by adding the following `<?import?>` directive to the `<head>` element.

```html
<?import namespace="Office" implementation="VBIOLET.htc" ?>
```

> [!NOTE]
> To use the VBIOLET library in your HTA, you must NOT have enabled HTML5 support in your HTA by using `<meta http-equiv="x-ua-compatible" content="ie=9">`. Otherwise, VBIOLET won't work in your application.

## Basic Usage
Then, within your `<head>` element, you can use the `<Office:VisualBasic>` element which represents "a Visual Basic module". You can enclose your desired Visual Basic code within this element. The given Visual Basic code must define one or more functions/subs; the ones that are marked `Public` can later be called from the scripts of the HTA. For example:

```html
<Office:VisualBasic id="VB">
Public Declare Function SetCursorPos Lib "user32.dll" (ByVal x As Long, ByVal y As Long) As Long

Public Function MoveCursor(ByVal x As Long, ByVal y As Long) As Long
    MoveCursor = SetCursorPos(x, y)
End Function
</Office:VisualBasic>
```

The `<Office:VisualBasic>` element must necessarily have an id, which is typically set to `VB`. Then in your HTA's script you can use the command `VB.Core.Run(...)` to call one of the public functions/subs of your Visual Basic module. The following example illustrates the use of this command:

```html
<script language="JScript">
result = VB.Core.Run("MoveCursor", 600, 200);
</script>
```

## Loading the VB Code from an External File
Rather than placing your Visual Basic code directly within the `<Office:VisualBasic>` element, you can use the `src` attribute of that element to load the Visual Basic code from an external source file. Set the `src` attribute of the `<Office:VisualBasic>` element to the relative path of the file that contains the Visual Basic code. For example:

```html
<Office:VisualBasic id="VB" src="Module.vb" />
```
