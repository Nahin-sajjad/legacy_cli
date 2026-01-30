<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_products.asp'-->

<%	

	task = Request.QueryString("task")
	
'	+++++	Standard width and height of product images
'	Update in admin/image_browse.asp, admin/image_upload.asp and admin/tools.asp pages
	imageX = 200 ' max width allowed
	imageY = 240 ' max height allowed
	thumbX = 120 ' max thumbnail image width allowed
	thumbY = 140 ' max thumbnail image height allowed
	
	server.ScriptTimeout = 1200 ' 10 minutes
	
'	+++++	Define page vars
	frameName = "tools"
	tableWidth = 600
	colSpan = 2

	pageTitle = "Pricing Schedule"
'	if task <> "" then pageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"
	
	set rsDB = Server.CreateObject("ADODB.Recordset")

	sub removeImage(imagePath)
		if fs.FileExists(imagePath) then
			fs.DeleteFile (imagePath)
			iCount = iCount + 1
		end if
'		Response.Write("<tr><TD>imagePath=" & imagePath & "</td></tr>" )
	end sub

	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	dim msgtext, pageSingle
	pageSingle = "item"
	pageMultiple = "items"
	pageInfoNewHtml = "<a href='" & "products_edit.asp?itemID=0'><img src='../images/system/icon_system_" & "products_new.gif' width='18' height='18' border='0'></a>&nbsp;<a href='" & "products_edit.asp?itemID=0' class='linkMed'>Add a new " & pageSingle & "</a>"
	
	select case Request.QueryString("msgCode")
		case "0"			
			msgText = "The ID# for that " & pageSingle & " is OK but the database record could not be found.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "1"
			msgText = "The ID# for that " & pageSingle & " could not be determined.<br><font color='#990000'>No actions were completed.</font><br>&nbsp;"
		case "2"
			msgText = "The " & pageSingle & " has been updated <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "3"
			msgText = "The new " & pageSingle & " has been added to the database <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "4"
			delText = Request.QueryString("delCount") & " " & pageMultiple & " have"
			if Request.QueryString("delCount") = "1" then delText = "1 " & pageSingle & " has"
			msgText = delText & " been de-activated <font color='#009900'>successfully</font>.<br>&nbsp;"
		case else
			msgText = ""
	end select

%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>
<link rel="stylesheet" href="../styles.css" type="text/css">	
</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<%
	if task = "productList" then ' List all products and prices
		tableWidth = 800
		colspan = 7
%>		
	<div align="center"><center>
	<table class="tableStyle2a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
	  <tr class="heading1">
		<td width="<%=tableWidth-20%>"><img src='../images/spacer.gif' width="<%=tableWidth-20%>" height="1"></td>
		<td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
	  </tr>
	  <tr class="heading1">
	    <td align="left" height='26'><br /><%=pageTitle%></td>
	    <td align="right" valign="bottom"><%=pageIconHtml%></td>
	  </tr>
	</table>
	</center></div>
	
	  <div align='center'><center>
		<%call displayMsg(msgText) ' ../ssi/functions_record_display
		%>
	  <table class='fontMed' border='1' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
		<tr>
			<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfoNewHtml%><br>&nbsp;</td>
		</tr>
		<tr>
		  <td colspan="<%=colspan%>"><font class="fontHeading"><%=application("companyName")%> Pricing Schedule:</font>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<font class="fontSmall">(Print in landscape orientation)</font></td>
		</tr>
		<tr>
		  <td colspan="<%=colspan%>" style="line-height:4px;">&nbsp;</td>
		</tr>
		<tr class="tableHeading">
		  <th align="left" valign="bottom">&nbsp;SERVICE/PRODUCT&nbsp;</th>
		  <th align="center" valign="bottom">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;FOR-&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<br />&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;PROFIT&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</th>
		  <th align="center" valign="bottom">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;NON-&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<br />&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;PROFIT&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</th>
		  <th align="center" valign="bottom">&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;GOV'T&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;</th>
		  <th align="center" valign="bottom">&nbsp;NON-CGU&nbsp;<br />&nbsp;STUDENT RESEARCHER&nbsp;</th>
		  <th align="center" valign="bottom">&nbsp;CGU STUDENT RESEARCHER&nbsp;</th>
		  <th align="center" valign="bottom">&nbsp;CATEGORY&nbsp;</th>
		  <!--
		  <td align="left" valign="bottom">ID#</td>
		  <td align="left" valign="bottom">Item #</td>
		  <td align="left" valign="bottom">Service/Product</td>
		  <td align="right" valign="bottom">Cost&nbsp;&nbsp;&nbsp;</td>
		  <td align="right" valign="bottom">Price&nbsp;&nbsp;&nbsp;</td>
		  <td align="right" valign="bottom">Pro&nbsp;&nbsp;&nbsp;</td>
		  <td align="center" valign="bottom">Stock</td>
		  <td align="center" valign="bottom">Category</td>
		  <td align="center" valign="bottom">Supplier</td>
		  -->
		</tr>
		<tr>
		  <td colspan="<%=colspan%>" style="line-height:4px;">&nbsp;</td>
		</tr>
<%
	'	SQL = "SELECT items.itemID, items.itemNum, items.itemName, items.itemWholesaleCost, items.itemRetailPrice, items.proPrice, items.itemStock, category.categoryName, items.manID, manufacturers.manName, items.supplierID, suppliers.supplierName FROM ((items LEFT JOIN category ON category.catID=items.catID) LEFT JOIN manufacturers ON items.manID=manufacturers.manID) LEFT JOIN suppliers ON items.supplierID=suppliers.supplierID ORDER BY manName,itemNum"
		SQL = "SELECT items.itemID, items.itemNum, items.itemName, items.itemWholesaleCost, items.itemRetailPrice, items.itemStock, category.categoryName, items.manID, manufacturers.manName, items.supplierID, suppliers.supplierName, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.itemPrice6, items.activeRecord, items.sortOrder FROM ((items LEFT JOIN category ON category.catID=items.catID) LEFT JOIN manufacturers ON items.manID=manufacturers.manID) LEFT JOIN suppliers ON items.supplierID=suppliers.supplierID ORDER BY sortOrder,categoryName,manName,itemNum"
		'ALTER TABLE items ADD sortOrder int
'		Response.Write("SQL=" & sql)
		rsDB.CursorLocation = 3
		rsDB.Open SQL, productsConn,1,1		
		rCount = rsDB.recordCount
		bg = "tableFont"
		oldManName = ""
		while not rsDB.EOF
			itemID = rsDB("itemID")
			IDlink = "<a href='products_edit.asp?itemID=" & itemID & "' class='tableLink'>" & itemID & "</a>"
			categoryName = rsDB("categoryName")
			'if len(categoryName) > 12 then categoryName = left(categoryName,12) & ""
			
			itemNum = rsDB("itemNum")
			itemNumLink = "<a href='products_edit.asp?itemID=" & itemID & "' class='tableLink'>" & itemNum & "</a>"
			activeRecord = CBool(rsDB("activeRecord"))

			itemName = rsDB("itemName")
			if not activeRecord then
				itemName="<strike>" & itemName & "</strike>"
			end if
		'	if len(itemName) > 50 then itemName = left(itemName,49) & ".."
			itemNamelink = "<a href='products_edit.asp?itemID=" & itemID & "' class='tableLink' style='color:#0000ff;'>" & itemName & "</a>"
			
		'	wCost = currencyTest(rsDB("itemWholesaleCost"))
			rCost = currencyTest(rsDB("itemRetailPrice"))
		'	proPrice = currencyTest(rsDB("proPrice"))
			itemStock = rsDB("itemStock")

			forProfitCost = currencyTest(rsDB("itemRetailPrice"))
			nonProfitCost = currencyTest(rsDB("itemPrice2"))
			govtCost = currencyTest(rsDB("itemPrice3"))
			nonCGUStudentResCost = currencyTest(rsDB("itemPrice6"))
			CGUStudentResCost = currencyTest(rsDB("itemPrice4"))
			
			manID = rsDB("manID")
			manName = rsDB("manName")
			if not isNull(manName) then
'				if len(manName) > 12 then manName = left(manName,12) & ""
				manNameLink = "<a href='manufacturers_edit.asp?ID=" & manID & "' class='tableHeadingLink'>" & manName & "</a>"
				else
					manName = "Manufacturer unknown"
					manNameLink = "Manufacturer unknown"
			end if

			supplierID = rsDB("supplierID")
			supplierName = rsDB("supplierName")
			if not isNull(supplierName) then
'				supplierName = cStr(supplierName)
				supplierName = left(supplierName,9) & ""
				supplierNameLink = "<a href='suppliers_edit.asp?ID=" & supplierID & "' class='tableLink'>" & supplierName & "</a>"
				else
					supplierName = "N/A"
					supplierNameLink = "N/A"
			end if
			manNameLink = "" ' ASI specific
			
			if bg = "tableFont" then
				bg = "tableFont2"
				else
					bg = "tableFont"
			end if
			
'			if manName <> oldManName then
'				Response.Write("<tr><td colspan='" & colspan & "' class='fontSmall'>&nbsp;<br><font class='tableHeading'><b>" & manNameLink & "</b></font><br><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td></tr>" & chr(10))
'				oldManName = manName
'				bg = "tableFont"
'			end if
			forProfitCost = currencyTest(rsDB("itemRetailPrice"))
			if forProfitCost = "-$1.00" then forProfitCost = "N/A"
			if forProfitCost = "-$2.00" then forProfitCost = "Incl w/Instr"
			nonProfitCost = currencyTest(rsDB("itemPrice2"))
			if nonProfitCost = "-$1.00" then nonProfitCost = "N/A"
			if nonProfitCost = "-$2.00" then nonProfitCost = "Incl w/Instr"
			govtCost = currencyTest(rsDB("itemPrice3"))
			if govtCost = "-$1.00" then govtCost = "N/A"
			if govtCost = "-$2.00" then govtCost = "Incl w/Instr"
			nonCGUStudentResCost = currencyTest(rsDB("itemPrice6"))
			if nonCGUStudentResCost = "-$1.00" then nonCGUStudentResCost = "N/A"
			if nonCGUStudentResCost = "-$2.00" then nonCGUStudentResCost = "Incl w/Instr"
			CGUStudentResCost = currencyTest(rsDB("itemPrice4"))
			if CGUStudentResCost = "-$1.00" then CGUStudentResCost = "N/A"
			if CGUStudentResCost = "-$2.00" then CGUStudentResCost = "Incl w/Instr"
%>
			<tr class="<%=bg%>">
				<td align="left">&nbsp;<%=itemNamelink%>&nbsp;<%if session("adminID")=21 then%>(<%=rsDB("sortOrder")%>)(<%=itemNum%>)(<%=itemID%>)<%end if%></td>
				<td align="right">&nbsp;<%=forProfitCost%>&nbsp;</td>
				<td align="right">&nbsp;<%=nonProfitCost%>&nbsp;</td>
				<td align="right">&nbsp;<%=govtCost%>&nbsp;</td>
				<td align="right">&nbsp;<%=nonCGUStudentResCost%>&nbsp;</td>
				<td align="right">&nbsp;<%=CGUStudentResCost%>&nbsp;</td>
				<td align="center">&nbsp;<%=categoryName%>&nbsp;</td>
			</tr>  
<%		
			rsDB.MoveNext
		wend
		rsDB.close
		set rsDB = Nothing
		
%>
		<tr>
		  <td colspan="<%=colspan%>" style="line-height:4px;">&nbsp;</td>
		</tr>
		<tr>
		  <td colspan="<%=colspan%>" class="fontMed">There are <%=rCount%> products in the database.</td>
		</tr>
	  </table></center>
	  </div>
<%
	end if ' task="productList"
	
	colSpan = 2
	tableWidth = 600
%>

<%if msgText <> "" then%>
	<div align="center"><center>
	<table class="fontMed" width="<%=tableWidth%>" border="0" cellpadding="0" cellspacing="0">
	<%
		if msgText <> "" then msgText = msgText & "<br>&nbsp;"
		call displayMsg(msgText) ' ../ssi/functions_extras.asp
	%>
	</table>
	</center></div>
<%end if%>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
