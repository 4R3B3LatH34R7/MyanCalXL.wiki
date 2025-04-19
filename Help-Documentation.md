# 1.Introduction
There are 3 main methods to get help on parameter/argument list when it comes to MS Excel UDFs, that I am currently aware of.
It is actually frustrating to call a custom-made UDF from Worksheet UI especially if it requires a lot of arguments.

Currently **toMMRDate** has 6 possible arguments that could be passed:
1. _WesternDate_
2. _returnLanguage_
3. _returnMMRMonthType_
4. _returnDoW_
5. _WaningAsAfterFullMoon and_
6. _returnDetails_
The details of each argument can be found [here](https://github.com/4R3B3LatH34R7/MyanCalXL/wiki/1.toMMRDate#1a-list-of-parameters).

And **toWesternDate** has only 1 argument requirement:
1. _MMRDate_
The details can be found [here](https://github.com/4R3B3LatH34R7/MyanCalXL/wiki/2.toWesternDate#21list-of-parametersarguments)


# 2.How to get help
While it is nice and easy to find help documentation on the web [here](https://github.com/4R3B3LatH34R7/MyanCalXL/wiki), it is not so easy from the Excel Worksheet UI because Excel never really bothers to allow customer-made UDFs the privilege of their own built-in function/formulas.\
I found this very frustrating, since the toMMRDate can be used with a complicated list arguments to tailor its output to the users' needs.\
Even I can't remember the which parameter is what or the order in which they come, therefore, I decided to find ways to help the user get help on parameters that they can pass to these UDFs.

## 2.1.Keyboard shortcut/key combination
I found that pressing the Ctrl+Shift+A key combination causes Excel to show the parameter names declared in VBA, inside the argument list in Excel UI. However, it just stops it's helpfulness there.

## 2.2.fx button on the left of the formula bar
Before typing = inside a cell, users can press the fx button and they can choose from among the formula categories and if they find what they want, in the list, they can just select it from there and Excel will show a window with input boxes as well as descriptive text for each argument.\
This feature does not automatically get granted to the user, however.\
A user has to run a VBA sub to register the UDF to Excel to get this help functionality, for every Excel session.\
This wouldn't be a problem if the user is using an addin or a macro-enabled Excel file which could call this registerUDF sub from the Workbook.Open event.\
However, since I am providing the code to my 2 UDFs, the users would have to save them to a macro-enabled file which would be dedicated to dealing with Myanmar Dates only <b>without actually registering the UDF to Excel fx button</b>.\
<b>Users could/should run the registerUDF sub from Immediate window to manually add the UDF's info the Excel fx button.</b>

## 2.3.Built-in Intellisense style formula info
Well, this may not be suitable for the average users but in reality, it's not really that complicated.\
And I, for one, believes that by far, this is the best method to enable custom-made UDFs to look like built-in formulas.\
I believe that the it's well worth the effort.\
I am using the [Excel-DNA.IntelliSense](https://github.com/Excel-DNA/IntelliSense). Credits and thanks go to them.\
The steps/requirements for making the feature comes to life are outlined below.
<ol>
<li>Get the Excel-DNA.IntelliSense.xll from the releases page (get 64bit version if it's a 64bit Excel).</li>
<li>Put the .xll in the "C:\Users\<b>UserName</b>\AppData\Roaming\Microsoft\AddIns\ExcelDna.IntelliSense.xll"</li>
<li>Placing the .xll file inside the Addins folder is <b>NOT enough</b> to get it working!!!<br />
I found out the hard way.<br />
After I placed the .xll, I can see it in Excel->Developer->Add-Ins but I can't make the checkmark stick.<br />
Every time, I ticked and close it, it just went away.<br />
<li>After searching for a solution, I found <a href="https://www.contextures.com/exceladdins.html">that</a>, from the .xll's rightclick context menu, it needs to be <b>Unblock</b>ed.<br />
Only after that it becomes selected and enabled in Excel. Phew!</li>
<li>After that I needed to add the _IntelliSense_ worksheet, save and re-open the workbook to finally get it working.</li>
</ol>

So when it's working, the intellisense style argument information is like a godsend.\
If the users do not wish to be bother by these easy steps, I will probably bother to upload the fully functional .xlsm or .xlsb in the Releases section.

## 2.4.chm Help file
A Microsoft Compiled HTML Help - .chm help file will be shared together with the .xlsm file.\
<b>It must be placed in the same directory as the .xlsm file.</b>\
Users can click on the blue link while typing up the UDF as shown in the .gif below or directly open the .chm file to read through help documentation.
***

How those three methods can be used to get info on UDF arguments can be found in the .gif below.

<img src="https://github.com/4R3B3LatH34R7/MyanCalXL/blob/main/images/helpDocsHow3ways.gif" width="100%" height="100%"/> </br>

***

# 3.How to setup help
Unfortunately, every convenience comes only at a price.\
While I could create a .msi package to setup everything, I am not going to do that _as of now_ because I believe that the users should get their hands dirty once in a while so that they can get a chance to learn to appreciate what/how far the Devs had to go, to make their lives easier.


In this section, I will try to outline the prerequisites/steps in setting up the help documentation for this UDF.

## 3.1.Ctrl+Shift+A key combination
There is no extra effort needed to prepare for getting this type of help information.\
The user just have to press Ctrl+Shift+a after typing like =toMMRDate( and leave the cursor on the right of open parenthesis, in the formula bar.\
This is a builtin feature from Excel.

## 3.2.fx button help
The fx button help requires running the registerUDF subroutine.\
This could be done by either manually by users or ThisWorkbook.Open event which could be taken care of by me.\
But if the users just want to use the UDF in workbooks other than the provided one, they will have to manually add code in that another workbook's ThisWorkbook.Open event or manually run the sub in that Workbook.

## 3.3.Excel-DNA Intellisense
This is the best help method but it requires the most complicated steps.\
The outline of the steps are:
1. Download the latest stable release of Excel-DNA Intellisense from their [GitHub Releases Page](https://github.com/Excel-DNA/IntelliSense/releases).\
Just be careful to download x64 or x32 based on your Windows/Excel architecture. I have Office2010 32bit on 64bit Windows, so I downloaded 32bit xll.
2. Put the downloaded .xll in <ins>C:\Users\\***UserName***\AppData\Roaming\Microsoft\AddIns\ExcelDna.IntelliSense.xll</ins>.
3. In Windows Explorer, right click on that .xll and choose *UNBLOCK*. This step is EXTREMELY important.
4. Enable that addin from Excel->Developer->Add-ins->Excel-DNA Intellisense host
5. Make sure that a worksheet named _IntelliSense_ exists in the workbook which maybe set as xlHidden from Worksheet UI or xlVeryHidden from VBIDE.

## 3.4.MyanCalXL .chm
This MS Compiled HTML Help file is also available from [Releases](https://github.com/4R3B3LatH34R7/MyanCalXL/releases) section.\
While it can be placed anywhere, it is best placed in the same directory as MyanCalXL.xlsm to be able to click the link from Intellisense help.\
It can be directly opened for getting help documentation.

## 3.5.Online help
Users of MyanCalXL can always read through this repo's Wiki to get explanation on everything concerning it's usage and other information.