<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Tasks on this page:
'	load common variables

'	Routines:
'	createCategoryDropDown (1)
'	createDepartmentDropDown (2)
'	createManDropDown (3)

'	updateSummarySource (4)
'	updateDetailsSource (5)

'	createCategoryListings (6)
'	createDepartmentListings (7)
'	createManufacturerListings (8)

'	createCatNavMenu (9)
'	createDepNavMenu (10) ' nav_dept.htm

'	createProductsIndexList (11)
'	createCatIndex (12)
'	createDepIndex (13)
'	createManIndex (14)

'	createFeaturedListings(15)

	Response.Buffer = true

	task = Request.QueryString("task")
	autoCreate = false
	if task = "auto" then
		autoCreate = true
		else
			if not session("passAccess") then Response.Redirect("login.asp?task=logout")
	end if
	
	displayCount = 3 ' number of samples to create
	serverFileName = "" ' define global var
	rCount = 0 ' define global var
	routineError = false
	
	server.ScriptTimeout = 2400 ' 10 minutes
	set fs = CreateObject("Scripting.FileSystemObject") ' open for whole page
	set rsDB = Server.CreateObject("ADODB.Recordset") ' open for whole page
%>

	<!--#include virtual='/ssi/dbconn.asp'-->

	<!--#include virtual='/ssi/functions_record_display.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->

	<!--#include virtual='/ssi/functions_static.asp'-->

	<!--#include virtual='/ssi/functions_products.asp'-->

	<!--#include virtual='/ssi/functions_accounts.asp'-->

<%
'	+++++	Define page vars	
	pageSingle = "tool"
	pageMultiple = "tools"
	rCountText = "<!-!> on file."'	<!-!> is replaced on display
	frameName = "tools_static"

	tableWidth = 600
	colSpan = 1

	subExtraWidth = 12
	subTableWidth = 530 - subExtraWidth
	
	pageTitle = "File system based static file tools"
	basePageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"

	baseTitleTag = "PS: "
	baseMetaDescription = application("companyName") & " offers mountain rescue, backcountry equipment and snow safety gear to rescue professionals."
	
'	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	pageIconHtml = "<img src='../images/system/icon_system_tools.gif' width='18' height='18'>"

%>
 
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<style>
	.inputFieldComment { background-color: #eeeeee; font-family: Verdana; font-size: 11px; height: 17px; width: 300px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.textareaFieldClass { background-color: #eeeeee; font-family: Verdana; font-size: 11px; width: 400px; border: #000000; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

<link rel="stylesheet" href="../styles.css" type="text/css">

</head>

<body background='../images/background.gif' bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr class="heading1">
	<td width="<%=tableWidth-20%>"><img src='../images/spacer.gif' width="<%=tableWidth-20%>" height="1"></td>
	<td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
  </tr>
  <tr class="heading1">
    <td align="left" height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align="right" valign="bottom"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>
<%
	if task = "" then task = Request.Form("task")
	if task <> "" then ' load common variables		
'		Check for shipping discount
		shipDisplayDiscount = false
		shipDiscountPercent = 0
		shipDiscountName = ""
		colorCode = "000000"
		shipDiscountThreshold = 0
		activeRetail = false
		activePro = false
		activeInternational = false
		shippingDiscountHtml = ""'getShippingDiscountText() ' ../ssi/functions_accounts

'		Check for site-wide sale
		displayDiscount = false
		discountPercent = 0
		discountName = ""
		colorCode = "000000"
		discountDesc = ""
		discountHtml = ""'getDiscountText() '  ../ssi/functions_accounts
	
		block1Msg = ""
		if shippingDiscountHtml <> "" then block1Msg = block1Msg & shippingDiscountHtml
		if discountHtml <> "" then block1Msg = block1Msg & discountHtml
		
'		Site-wide sale or shipping discount message
'		block1Msg = "test message"
		msgTableWidth = 530
		if block1Msg <> "" then ' add sale information
			discountBlockMsg = discountBlockMsg & "<table class='tableStyle2m' align='center' cellpadding='0' cellspacing='0' width='" & msgTableWidth & "'>" & chr(10)
			discountBlockMsg = discountBlockMsg & block1Msg & chr(10)
			discountBlockMsg = discountBlockMsg & "</table>" & chr(10)
		end if
'		Response.Write(discountBlockMsg)
		
	end if ' task <> ""
	
	
'	++++++++++++++++++++++++++++++++++
	if task = "createCategoryDropDown" or autoCreate then ' create static category drop down menu
		dropDownHtml = getCategoryDropDownHtml()
	
'		Save file to server
'		Response.Write("<br>serverFileName=" & serverFileName) ' set in getCategoryDropDownHtml
		if saveFileToServer(serverFileName,dropDownHtml) then ' true if saved

			subMsgText(1,0) = "The " & application("generatedFilesFolder") & "\menu_cats.htm category drop down menu has been created <font color='#009900'>successfully</font>.<br>&nbsp;"
			subMsgText(1,0) = subMsgText(1,0) & "<img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("generatedFilesFolder") & "/menu_cats.htm',100,300);"" class='linkMed'>View " & application("generatedFilesFolder") & "\menu_cats.htm</a>"
				
			subMsgText(1,1) = "<b>" & formatS(rCount,"category is","categories are") & " in the category menu_cats.htm file</b>:<br>"
			subMsgText(1,1) = subMsgText(1,1) & "<textarea class='textareaFieldClass' name='comment' cols='32' rows='" & rCount+6 & "' wrap='virtual'>" & dropDownHtml & "</textarea>"
							
			else ' Not saved
				routineError = true
				subMsgText(1,2) = "The " & serverFileName & "<br>category drop down menu <font color='#990000'>could not be saved</font>.<br>&nbsp;"
		end if
	end if ' createCategoryDropDown


'	++++++++++++++++++++++++++++++++++
	if task = "notUsed" then ' createDepartmentDropDown" or autoCreate then ' create static department drop down menu
		dropDownHtml = getDepDropDownHtml()
	
'		Save file to server
'		Response.Write("<br>serverFileName=" & serverFileName) ' set in getDepDropDownHtml
		if dropDownHtml <> "" and saveFileToServer(serverFileName,dropDownHtml) then ' true if saved

			subMsgText(2,0) = "The " & application("generatedFilesFolder") & "\menu_deps.htm department drop down menu has been created <font color='#009900'>successfully</font>.<br>&nbsp;"
			subMsgText(2,0) = subMsgText(2,0) & "<img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("generatedFilesFolder") & "/menu_deps.htm',100,300);"" class='linkMed'>View " & application("generatedFilesFolder") & "\menu_deps.htm</a>"
					
			subMsgText(2,1) = "<b>" & formatS(rCount,"department is","departments are") & " in the department menu_deps.htm file</b>:<br>"
			subMsgText(2,1) = subMsgText(2,1) & "<textarea class='textareaFieldClass' name='comment' cols='32' rows='" & rCount+6 & "' wrap='virtual'>" & dropDownHtml & "</textarea>"
								
			else ' Not saved
				routineError = true
				subMsgText(2,2) = "The " & serverFileName & "<br>department drop down menu <font color='#990000'>could not be saved</font>.<br>&nbsp;"
		end if
	end if ' createDepartmentDropDown


'	++++++++++++++++++++++++++++++++++
	if task = "notUsed" then ' createManDropDown" or autoCreate then ' create static manufacturer drop down menu
		dropDownHtml = getManDropDownHtml()
	
'		Save file to server
'		Response.Write("<br>serverFileName=" & serverFileName) ' set in getManDropDownHtml
		if saveFileToServer(serverFileName,dropDownHtml) then ' true if saved

			subMsgText(3,0) = "The " & application("generatedFilesFolder") & "\menu_mans.htm manufacturer drop down menu has been created <font color='#009900'>successfully</font>.<br>&nbsp;"
			subMsgText(3,0) = subMsgText(3,0) & "<img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("generatedFilesFolder") & "/menu_mans.htm',100,300);"" class='linkMed'>View " & application("generatedFilesFolder") & "\menu_mans.htm</a>"
				
			subMsgText(3,1) = "<b>" & formatS(rCount,"manufacturer is","manufacturers are") & " in the manufacturer menu_mans.htm file</b>:<br>"
			subMsgText(3,1) = subMsgText(3,1) & "<textarea class='textareaFieldClass' name='comment' cols='32' rows='" & rCount+6 & "' wrap='virtual'>" & dropDownHtml & "</textarea>"
							
			else ' Not saved
				routineError = true
				subMsgText(3,2) = "The " & serverFileName & "<br>manufacturer drop down menu <font color='#990000'>could not be saved</font>.<br>&nbsp;"
		end if
	end if ' createManDropDown


'	++++++++++++++++++++++++++++++++++
	if task = "updateSummarySource" or autoCreate then
'		create generated/summary/summary_xx.htm files
	'	SQL = "SELECT items.itemID, items.activeRecord, items.proPrice, items.itemNum, items.itemName, items.itemStock, items.itemRetailPrice, items.clearanceItem, items.clearancePrice, items.description, items.description2, items.shipCost, items.catID, items.itemWeight, items.itemWeightOzs, items.manPartNum, items.manID, items.material, category.categoryName, manufacturers.manName FROM (items LEFT JOIN category ON category.catID=items.catID) LEFT JOIN manufacturers ON items.manID=manufacturers.manID"
		SQL = "SELECT items.itemID, items.activeRecord, items.itemNum, items.itemName, items.itemStock, items.itemRetailPrice, items.clearanceItem, items.clearancePrice, items.description, items.description2, items.shipCost, items.catID, items.itemWeight, items.itemWeightOzs, items.manPartNum, items.manID, category.categoryName, manufacturers.manName FROM (items LEFT JOIN category ON category.catID=items.catID) LEFT JOIN manufacturers ON items.manID=manufacturers.manID"
		SQLLimit=""
		if Request.Form("sampleOnly") = "true" then SQLLimit = " LIMIT 1"
		whereSQL = " WHERE itemID>0 AND items.activeRecord=true ORDER BY itemID"
'		Response.Write("SQL=" & SQL & whereSQL & orderBy)
'		Response.flush
		rsDB.CursorLocation = 3
		rsDB.Open SQL & whereSQL & orderBy & SQLLimit, productsConn, 1,1
		rCount = rsDB.recordcount
		counter = 0
		while Not rsDB.EOF
			counter = counter + 1
			itemID = rsDB("itemID")
			summaryListingHtml = getItemSourceHtml(itemID,false) ' true = show details: false = product summary

			serverFileName = server.MapPath("/" & application("generatedFilesFolder")) & "\summary\summary_" & itemID & ".htm"' path and name on server
'			Response.Write("<br>serverFileName=" & serverFileName)
			call saveFileToServer(serverFileName,summaryListingHtml) ' true if saved

			rsDB.MoveNext
  		wend
  		
		rsDB.Close
		
		if counter > 0 then
			subMsgText(4,0) = formatS(counter,"product summary file has","product summary files have") & " been created <font color='#009900'>successfully</font>.<br>&nbsp;"
		'	subMsgText(4,0) = subMsgText(4,0) & "<img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("itemDisplayFolder") & "/item_2.asp',600,800);"" class='linkMed'>View itemID #2 static product webpage</a>"
			subMsgText(4,0) = subMsgText(4,0) & "<img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("generatedFilesFolder") & "/summary/summary_2.htm',500,640);"" class='linkMed'>View itemID #2 static summary file</a>"
						
			subMsgText(4,1) = "&nbsp;<br>Product summary blocks are 530 pixels wide.<br>&nbsp;<br>"
			subMsgText(4,1) = subMsgText(4,1) & summaryListingHtml
			else ' no records found
				routineError = true
				subMsgText(4,2) = "Items in the database could not be found to create the static files."
		end if
	end if ' updateSummarySource


'	++++++++++++++++++++++++++++++++++
	if task = "updateDetailsSource" or autoCreate then
'		create generated/details/details_xx.htm files and equipment/item_xx.asp

	'	SQL = "SELECT items.itemID, items.activeRecord, items.proPrice, items.itemNum, items.itemName, items.itemStock, items.itemRetailPrice, items.clearanceItem, items.clearancePrice, items.description, items.description2, items.shipCost, items.catID, items.itemWeight, items.itemWeightOzs, items.manPartNum, items.manID, items.material, category.categoryName, manufacturers.manName FROM (items LEFT JOIN category ON category.catID=items.catID) LEFT JOIN manufacturers ON items.manID=manufacturers.manID"
		SQL = "SELECT items.itemID, items.activeRecord, items.itemNum, items.itemName, items.itemStock, items.itemRetailPrice, items.clearanceItem, items.clearancePrice, items.description, items.description2, items.shipCost, items.catID, items.itemWeight, items.itemWeightOzs, items.manPartNum, items.manID, category.categoryName, manufacturers.manName FROM (items LEFT JOIN category ON category.catID=items.catID) LEFT JOIN manufacturers ON items.manID=manufacturers.manID"
		SQLLimit=""
		if Request.Form("sampleOnly") = "true" then SQLLimit = " LIMIT 1"
		whereSQL = " WHERE items.activeRecord=true ORDER BY items.itemID" ' companyName
	'	Response.Write("SQL=" & SQL & whereSQL & orderBy)
		rsDB.CursorLocation = 3
		rsDB.Open SQL & whereSQL & orderBy & SQLLimit, productsConn, 1,1
		rCount = rsDB.recordCount
		counter = 0
		while Not rsDB.EOF ' make source files for /details
			counter = counter + 1
			itemID = rsDB("itemID")
			fullListingHtml = getItemSourceHtml(itemID,true) ' true = show details : false = product summary
			
'			Save file to server
			serverFileName = server.MapPath("/" & application("generatedFilesFolder")) & "/details/details_" & itemID & ".htm"' path and name on server
		'	Response.Write("<br>serverFileName=" & serverFileName )
		'	Response.flush
			call saveFileToServer(serverFileName,fullListingHtml) ' functions_static
			
			fullPageHeadHtml = getFullPageHeadHtml(productsTitleTag,productsMetaDescription,productsMetaKeywords) ' functions_static
			
			fullPageHeadHtml = fullPageHeadHtml & "<script language='javascript' type='text/javascript'>" & chr(10)
			fullPageHeadHtml = fullPageHeadHtml & "<!--" & chr(10)
			fullPageHeadHtml = fullPageHeadHtml & "var add_hover = new Image();add_hover.src = '../" & application("cartFolder") & "/images/cart/cart_add_hover.gif';" & chr(10)
			fullPageHeadHtml = fullPageHeadHtml & "//-->" & chr(10)
			fullPageHeadHtml = fullPageHeadHtml & "</script>" & chr(10)
	
'			Add <html> <head> and ssi's to fullListingHtml to create full html page with banner and nav
			itemPageHtml = getFullPageHtml(fullPageHeadHtml,fullListingHtml,true) ' functions_static
			
			serverFileName = server.MapPath("/" & application("itemDisplayFolder")) & "/item_" & itemID & ".asp"' path and name on server
'			Response.Write("<br>serverFileName=" & serverFileName )
			call saveFileToServer(serverFileName,itemPageHtml) ' functions_static

			rsDB.MoveNext
  		wend
  		
		rsDB.Close
		
		if counter > 0 then
			subMsgText(5,0) = formatS(counter,"product detail file has","product detail files have") & " been created <font color='#009900'>successfully</font>.<br>&nbsp;"
			subMsgText(5,0) = subMsgText(5,0) & "<img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("itemDisplayFolder") & "/item_2.asp',600,800);"" class='linkMed'>View itemID #2 static product webpage</a>"
			subMsgText(5,0) = subMsgText(5,0) & "<br><img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("generatedFilesFolder") & "/details/details_2.htm',500,640);"" class='linkMed'>View itemID #2 static details file</a>"
						
			subMsgText(5,1) = "&nbsp;<br>Product detail blocks are 530 pixels wide.<br>&nbsp;<br>"
			subMsgText(5,1) = subMsgText(5,1) & fullListingHtml
			else ' no records found
				routineError = true
				subMsgText(5,2) = "Items in the database could not be found to create the static files."
		end if
	end if ' updateDetailsSource

	if task = "createCategoryListings" or autoCreate then ' category_xx.asp files
		maximumID = 0
		rsDB.open "SELECT MAX(category.catID) AS maximumID FROM category WHERE catID > 0", productsConn,1,1
		if not rsDB.bof and not rsDB.EOF then maximumID = rsDB("maximumID")
		rsDB.Close
		counter = 0
		
		for cLoop = 1 to maximumID ' loop through categories
			rCount = 0
			rsDB.open "SELECT COUNT(itemID) AS rCount FROM items WHERE catID=" & cLoop & " AND activeRecord=true", productsConn,1,1
			if not rsDB.bof and not rsDB.EOF then rCount = rsDB("rCount")
			rsDB.Close
		
'			Set info used in <title> tags
			categoryName = "Default categoryName"
			keywords = "Default keywords"
			desc = "Default desc"
			
			SQL = "SELECT category.categoryName,category.keywords,category.desc FROM category WHERE activeRecord=true AND catID=" & cLoop
			rsDB.Open SQL, productsConn, 1, 1
			if not rsDB.bof and not rsDB.EOF then
				categoryName = rsDB("categoryName")
				keywords = rsDB("keywords")
				desc = rsDB("desc")
				rsDB.Close
				
'				Category found and active, create html
				listingPageHtml = ""
				listingPageHtml = getCategoryPageHtml(cLoop,rCount) ' functions_static
				
				if listingPageHtml <> "" then ' Save file to server
					counter = counter + 1	
					serverFileName = server.MapPath("/" & application("itemListsFolder") & "/category_" & cLoop & ".asp")' path and name on server
'					Response.Write("<br>serverFileName=" & serverFileName)
					call saveFileToServer(serverFileName,listingPageHtml) ' true if saved
				end if
	
				else ' no category found
					rsDB.Close
			end if
		next
		
		if counter > 0 then
			subMsgText(6,0) = formatS(counter,"category display file has","category display files have") & " been created <font color='#009900'>successfully</font>.<br>&nbsp;"
			subMsgText(6,0) = subMsgText(6,0) & "<img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("itemListsFolder") & "/category_" & maximumID & ".asp',600,800);"" class='linkMed'>View category #" & maximumID & " static product list webpage</a>"
			
			subMsgText(6,1) = "&nbsp;<br>" & replace(listingPageHtml,"<" & chr(37) & "Response.Buffer = true" & chr(37) & ">","")
			else ' no records found
				routineError = true
				subMsgText(6,2) = "Items in the database could not be found to create the static files."
		end if
	end if ' createCategoryListings
	
	
	if task = "notUsed" then ' "createDepartmentListings" or autoCreate then ' create static source for store/products_display.asp investment list
		maximumID = 0
		rsDB.open "SELECT MAX(departments.depID) AS maximumID FROM departments WHERE depID > 0", productsConn,1,1
		if not rsDB.bof and not rsDB.EOF then maximumID = rsDB("maximumID")
		rsDB.Close
		counter = 0
		
		for cLoop = 1 to maximumID ' loop through categories
			rCount = 0
			rsDB.open "SELECT COUNT(itemID) AS rCount FROM items WHERE depID=" & cLoop & " AND activeRecord=true", productsConn,1,1
			if not rsDB.bof and not rsDB.EOF then rCount = rsDB("rCount")
			rsDB.Close
		
'			Set info used in <title> tags
			departmentName = "Default departmentName"
			keywords = "Default keywords"
			desc = "Default desc"
			
			SQL = "SELECT departments.departmentName,departments.keywords,departments.desc FROM departments WHERE activeRecord=true AND depID=" & cLoop
			rsDB.Open SQL, productsConn, 1, 1
			if not rsDB.bof and not rsDB.EOF then
				departmentName = rsDB("departmentName")
				keywords = rsDB("keywords")
				desc = rsDB("desc")
				rsDB.Close
				
'				Department found and active, create html
				listingPageHtml = ""
				listingPageHtml = getDepartmentPageHtml(cLoop,rCount) ' functions_static
				
				if listingPageHtml <> "" then ' Save file to server
					counter = counter + 1	
					serverFileName = server.MapPath("/" & application("itemListsFolder") & "/department_" & cLoop & ".asp")' path and name on server
'					Response.Write("<br>serverFileName=" & serverFileName)
					call saveFileToServer(serverFileName,listingPageHtml) ' true if saved
				end if
	
				else ' no department found
					rsDB.Close
			end if
		next
		
		if counter > 0 then
			subMsgText(7,0) = formatS(counter,"department display file has","department display files have") & " been created <font color='#009900'>successfully</font>.<br>&nbsp;"
			subMsgText(7,0) = subMsgText(7,0) & "<img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("itemListsFolder") & "/department_" & maximumID & ".asp',600,800);"" class='linkMed'>View department #" & maximumID & " static product list webpage</a>"
			subMsgText(7,1) = "&nbsp;<br>" & replace(listingPageHtml,"<" & chr(37) & "Response.Buffer = true" & chr(37) & ">","")
			else ' no records found
				routineError = true
				subMsgText(7,2) = "Items in the database could not be found to create the static files."
		end if
	end if ' createDepartmentListings
	
	if task = "notUsed" then ' "createManufacturerListings" or autoCreate then ' create static source for store/products_display.asp investment list
		maximumID = 0
		rsDB.open "SELECT MAX(manufacturers.manID) AS maximumID FROM manufacturers WHERE manID > 0", productsConn,1,1
		if not rsDB.bof and not rsDB.EOF then maximumID = rsDB("maximumID")
		rsDB.Close
		counter = 0
		
		for cLoop = 1 to maximumID ' loop through manufacturers
			rCount = 0
			rsDB.open "SELECT COUNT(itemID) AS rCount FROM items WHERE manID=" & cLoop & " AND activeRecord=true", productsConn,1,1
			if not rsDB.bof and not rsDB.EOF then rCount = rsDB("rCount")
			rsDB.Close
		
'			Set info used in <title> tags
			manName = "Default manName"
			keywords = "Default keywords"
			desc = "Default desc"
			
			SQL = "SELECT manufacturers.manName,manufacturers.keywords,manufacturers.desc FROM manufacturers WHERE activeRecord=true AND manID=" & cLoop
			rsDB.Open SQL, productsConn, 1, 1
			if not rsDB.bof and not rsDB.EOF then
				manName = rsDB("manName")
				keywords = rsDB("keywords")
				desc = rsDB("desc")
				rsDB.Close
				
'				Manufacturer found and active, create html
				listingPageHtml = ""
				listingPageHtml = getManufacturerPageHtml(cLoop,rCount) ' functions_static
				
				if listingPageHtml <> "" then ' Save file to server
					counter = counter + 1	
					serverFileName = server.MapPath("/" & application("itemListsFolder") & "/manufacturer_" & cLoop & ".asp")' path and name on server
'					Response.Write("<br>serverFileName=" & serverFileName)
					call saveFileToServer(serverFileName,listingPageHtml) ' true if saved
				end if
	
				else ' no manufacturer found
					rsDB.Close
			end if
		next
		
		if counter > 0 then
			subMsgText(8,0) = formatS(counter,"manufacturer display file has","manufacturer display files have") & " been created <font color='#009900'>successfully</font>.<br>&nbsp;"
			subMsgText(8,0) = subMsgText(8,0) & "<img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("itemListsFolder") & "/manufacturer_" & maximumID & ".asp',600,800);"" class='linkMed'>View manufacturer #" & maximumID & " static product list webpage</a>"
			subMsgText(8,1) = "&nbsp;<br>" & replace(listingPageHtml,"<" & chr(37) & "Response.Buffer = true" & chr(37) & ">","")
			else ' no records found
				routineError = true
				subMsgText(8,2) = "Items in the database could not be found to create the static files."
		end if
	end if ' createManufacturerListings
	
	if task = "createCatNavMenu" or autoCreate then ' Create category nav menu application("generatedFilesFolder") & "\nav_cats.htm")
		if createCatNavMenu() then ' functions_static
			subMsgText(9,0) = "The <a href='../" & application("generatedFilesFolder") & "/nav_cats.htm' class='linkMed' target='_blank'>" & serverFileName & "</a> <br>category navigation menu has been created <font color='#009900'>successfully</font>.<br>&nbsp;"
			else ' no file saved
				routineError = true
				subMsgText(9,2) = "There was an error and the<br>" & serverFileName & " category navigation menu <font color='#990000'>could not be saved</font>.<br>&nbsp;"
		end if
	end if ' createCatNavMenu
	
'	if task = "createDepNavMenu" or autoCreate then ' Create departments nav menu application("generatedFilesFolder") & "\nav_cats.htm")
'		if createDepNavMenu() then ' functions_static
'			subMsgText(10,0) = "The <a href='../" & application("generatedFilesFolder") & "\nav_deps.htm' class='linkMed' target='_blank'>" & serverFileName & "</a> <br>department navigation menu has been created <font color='#009900'>successfully</font>.<br>&nbsp;"
'			else ' no file saved
'				routineError = true
'				subMsgText(10,2) = "There was an error and the<br>" & serverFileName & " department navigation menu <font color='#990000'>could not be saved</font>.<br>&nbsp;"
'		end if
'	end if ' createDepNavMenu

	if task = "createProductsIndexList" or autoCreate then ' create static category_index.asp page
		call createProductsIndexListPage()	
	end if ' createProductsIndexList

	if task = "createCatIndex" or autoCreate then ' create static category_index.asp page
		call createCatIndexPage()	
	end if ' createCatIndex

'	if task = "createDepIndex" or autoCreate then ' create department_index.asp page
'		call createDepIndexPage()
'	end if ' createDepIndex

'	if task = "createManIndex" or autoCreate then ' create static manufacturer_index.asp page
'		call createManIndexPage()	
'	end if ' createManIndex
	
'	++++++++++++++++++++++++++++++++++
	if task = "createFeaturedListings" or autoCreate then ' create static category drop down menu
		if createFeaturedListingsFile(3) <> "" then
			subMsgText(15,0) = "The " & application("generatedFilesFolder") & "\items_featured.htm file has been created <font color='#009900'>successfully</font>.<br>&nbsp;"
			subMsgText(15,0) = subMsgText(15,0) & "<img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("generatedFilesFolder") & "/items_featured.htm',500,600);"" class='linkMed'>View the file</a>"
			else ' Not saved
				routineError = true
				subMsgText(15,2) = "There was an error and the<br>" & application("generatedFilesFolder") & "\items_featured.htm file <font color='#990000'>could not be saved</font>.<br>&nbsp;"
		end if
	end if ' createFeaturedListings
	

'	+++++	Display messages	
	if task <> "" then ' not first time to page - display a message
		Response.Write("<div align='center'><table class='tableStyle2a' border='0' cellpadding='0' cellspacing='0' width='" & tableWidth+4 & "'>" & chr(10))
		Response.Write("<tr class='heading2'><td height='22'>Tool status:</td></tr>" & chr(10))
		for cLoop = 1 to routineCount ' loop through routine messages
			theText = ""
			if subMsgText(cLoop,0) <> "" then theText = subMsgText(cLoop,0) ' status message
			if subMsgText(cLoop,2) <> "" then theText = subMsgText(cLoop,2) ' error message
			
			if theText <> "" then ' and not autoCreate then ' display status messages
  				call displayMsg(theText) ' ../ssi/functions_record_display
				if subMsgText(cLoop,1) <> "" then ' extraText
					Response.Write("<tr><td align='center' colspan='" & colSpan & "'>" & subMsgText(cLoop,1) & "</td></tr>" & chr(10))
				end if
			end if
		next
		Response.Write("  <tr><td align='center' colspan='" & colSpan & "'>&nbsp;</td></tr>" & chr(10))
		Response.Write("</table></center></div>" & chr(10))
	end if
	
	set rsDB = Nothing
	set fs = nothing
	server.ScriptTimeout = 90 ' default

'	+++++	Perform other automated tasks?
'	add as a separate scheduled task
'	if autoCreate then
'		Should the weekly Customer account and orders report be created?
'		if weekday(date()) = 2 then ' monday
'			Response.Redirect("http://www." & application("domainName") & "/admin/reports_accounts.asp?task=auto&week=last")
'			+++++	No re-direct back from this page
'		end if
'	end if

	tableWidth = 600
	colSpan = 3
%>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth+4%>" border="0" cellpadding="0" cellspacing="0">
  <tr class="heading2">
	<td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
    <td width="<%=tableWidth-245%>"><img src='../images/spacer.gif' width="<%=tableWidth-245%>" height="1"></td>
	<td width="225"><img src='../images/spacer.gif' width="225" height="1"></td>
  </tr>
  <tr class="heading2">
	<td colspan="<%=colSpan%>" height="22">Product tools:</td>
  </tr>

  <tr>
	<td colspan="<%=colSpan%>"><b>File system based static file system overview:</b><br>The website uses a database to store all product information.  In a typical application information is retrieved from the database as visitors request it, assembled into a web page and displayed to the website visitor. The static page technology works by creating individual web pages for all products ahead of time and then using the web servers file system to retreive them when needed.<br>
	&nbsp;<br>The static files are used so the database is only accessed once to create each file.  The file (web page) is created ahead of time, before a visitor to the website views the page.  This allows the file to be retrieved and displayed almost instantly instead of accessing the database to create the page.  More information on the Static Page Technology can be found in the <a class="linkMed" href="../admin/kb/readme_ps.doc" target="_parent">website overview document</a><br>
	&nbsp;<br></td>
  </tr>
  <tr>
	<td height="18" colspan="<%=colSpan%>"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="tools_static.asp?task=auto" class="linkMed">Create the set of all file system static files</a></td>
  </tr>
  <tr>
	<td height="18" align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>">This function is set up as a scheduled task on the server to run every night at 1:00am.<br>The task can also be performed manually by clicking the 'Create the set..' link above but please be aware that this task <b>can take up to 5 minutes</b> to complete.<br>&nbsp;</td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth+4%>" border="0" cellpadding="0" cellspacing="0">
  <tr class="heading2">
	<td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
    <td width="<%=tableWidth-245%>"><img src='../images/spacer.gif' width="<%=tableWidth-245%>" height="1"></td>
	<td width="225"><img src='../images/spacer.gif' width="225" height="1"></td>
  </tr>
  <tr class="heading2">
	<td colspan="<%=colSpan%>" height="22">Blocks of html code: <%=application("generatedFilesFolder")%>/ folder</td>
  </tr>
  <tr><!-- nav_cats.htm -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("generatedFilesFolder")%>/nav_cats.htm static file</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.createCatNavMenu.submit();" class="linkMed">Create the file</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" WIDTH="18" HEIGHT="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("generatedFilesFolder")%>/nav_cats.htm',500,300);" class="linkMed">View the file</a></td>
  </tr>
 <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>">This file contains the linked list of product categories that displays on the main site navigation menu when the 'Product Categories' collapsible menu is open. The file is named <%=application("generatedFilesFolder")%>/nav_cats.htm and is used by the ssi/nav.asp page.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr><!-- nav_deps.htm -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("generatedFilesFolder")%>/nav_deps.htm static file</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.createDepNavMenu.submit();" class="linkMed">Create the file</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" WIDTH="18" HEIGHT="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("generatedFilesFolder")%>/nav_deps.htm',500,300);" class="linkMed">View the file</a></td>
  </tr>
  <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>">This file contains the linked list of product departments that displays on the main site navigation menu when the 'Product Manufacturers' collapsible menu is open. The file is named <%=application("generatedFilesFolder")%>/nav_deps.htm and is used by the ssi/nav.asp page.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr><!-- /summary/summary_xx.htm -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("generatedFilesFolder")%>/summary/summary_<i><b>xx</b></i>.htm static files</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.updateSummarySource.submit();" class="linkMed">Create the set of files</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" WIDTH="18" HEIGHT="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("generatedFilesFolder")%>/summary/summary_2.htm',500,640);" class="linkMed">View itemID #2 static summary file</a></td>
  </tr>
  <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>">The summary_<i><b>xx</b></i>.htm files display the summary information and thumbnail image for an item.  Each item in the database has its own summary_<i><b>xx</b></i>.htm file for it. Theses files are used by the products_display.asp page when a custom products search using the database is done and by the automated system for creating the <%=application("itemListsFolder")%>/ static product category, department and manufacturer display pages.  The files are named <%=application("generatedFilesFolder")%>/summary/summary_<i><b>xx</b></i>.htm  <i><b>xx</b></i> = itemID</td>
  </tr>
  <tr>
	<td height="18" align="right"><img src='../images/spacer.gif' width="10" height="18">&nbsp;</td>
    <td colspan="<%=colSpan-1%>"><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="javascript:document.updateSummarySource.sampleOnly.value='true';document.updateSummarySource.submit();" class="linkMed">Create a product summary sample</a></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr><!-- /details/details.htm -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("generatedFilesFolder")%>/details/details_<i><b>xx</b></i>.htm static files</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.updateDetailsSource.submit();" class="linkMed">Create the set of files</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" WIDTH="18" HEIGHT="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("generatedFilesFolder")%>/details/details_2.htm',500,640);" class="linkMed">View itemID #2 static details file</a></td>
  </tr>
  <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>">details_<i><b>xx</b></i>.htm files display all available information and the large product image for an item.  Each item in the database has its own details_<i><b>xx</b></i>.htm file for it. These files are used by the automated system for creating the <%=application("itemDisplayFolder")%>/ static product details display pages. The cart_item_review.asp page also uses these files.
    &nbsp;<br><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="javascript:document.updateDetailsSource.sampleOnly.value='true';document.updateDetailsSource.submit();" class="linkMed">Create a product details sample</a><br></td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr><!-- generated/product_featured.asp -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("generatedFilesFolder")%>/product_featured.asp static file</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.createFeaturedListings.submit();" class="linkMed">Create the file</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" WIDTH="18" HEIGHT="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("generatedFilesFolder")%>/product_featured.asp',600,800);" class="linkMed">View the file</a></td>
  </tr>
  <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>">The <%=application("itemListsFolder")%>/product_featured.asp file displays three randomly selected item summary files for items set as 'featured'.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth+4%>" border="0" cellpadding="0" cellspacing="0">
  <tr class="heading2">
	<td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
    <td width="<%=tableWidth-245%>"><img src='../images/spacer.gif' width="<%=tableWidth-245%>" height="1"></td>
	<td width="225"><img src='../images/spacer.gif' width="225" height="1"></td>
  </tr>
  <tr class="heading2">
	<td colspan="<%=colSpan%>" height="22">Static product display: <%=application("itemListsFolder")%>/ folder</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;<b>Single display pages:</b></td>
  </tr>
  <tr><!-- products_index_list.asp -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("itemListsFolder")%>/products_index_list.asp static file</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.createProductsIndexList.submit();" class="linkMed">Create the file</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" WIDTH="18" HEIGHT="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("itemListsFolder")%>/products_index_list.asp',600,800);" class="linkMed">View the file</a></td>
  </tr>
 <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>">This web page displays a list of all active products. The file is named <%=application("itemListsFolder")%>/products_index_list.asp and provides links to all <%=application("itemDisplayFolder")%>/item_xx.asp pages.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr><!-- category_index.asp -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("itemListsFolder")%>/category_index.asp static file</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.createCatIndex.submit();" class="linkMed">Create the file</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" WIDTH="18" HEIGHT="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("itemListsFolder")%>/category_index.asp',600,800);" class="linkMed">View the file</a></td>
  </tr>
 <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>">This web page displays a list of all active product categories. The file is named <%=application("itemListsFolder")%>/category_index.asp and provides links to all category_xx.asp pages.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr><!-- department_index.asp -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("itemListsFolder")%>/department_index.asp static file</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.createDepIndex.submit();" class="linkMed">Create the file</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" WIDTH="18" HEIGHT="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("itemListsFolder")%>/department_index.asp',600,800);" class="linkMed">View the file</a></td>
  </tr>
 <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>">This web page displays a list of all active product departments. The file is named <%=application("itemListsFolder")%>/department_index.asp and provides links to all department_xx.asp pages.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr><!-- manufacturer_index.asp -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("itemListsFolder")%>/manufacturer_index.asp static file</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.createManIndex.submit();" class="linkMed">Create the file</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" WIDTH="18" HEIGHT="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("itemListsFolder")%>/manufacturer_index.asp',600,800);" class="linkMed">View the file</a></td>
  </tr>
 <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>">This web page displays a list of all active product manufacturers. The file is named <%=application("itemListsFolder")%>/manufacturer_index.asp and provides links to all manufacturer_xx.asp pages.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;<br>&nbsp;<b>Summary list pages:</b></td>
  </tr>
  <tr><!-- gear/category_xx.asp -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("itemListsFolder")%>/category_<i><b>xx</b></i>.asp static files</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.createCategoryListings.submit();" class="linkMed">Create the set of files</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" WIDTH="18" HEIGHT="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("itemListsFolder")%>/category_2.asp',600,800);" class="linkMed">View category #2 static product list webpage</a></td>
  </tr>
  <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>"><%=application("itemListsFolder")%>/category_<i><b>xx</b></i>.asp files display lists of products that are in the same category. One product summary category static file is created for each category of products by putting together a series of individual product summary files.  <i><b>xx</b></i> = catID</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr><!-- gear/department_xx.asp -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("itemListsFolder")%>/department_<i><b>xx</b></i>.asp static files</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.createDepartmentListings.submit();" class="linkMed">Create the set of files</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" WIDTH="18" HEIGHT="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("itemListsFolder")%>/department_2.asp',600,800);" class="linkMed">View department #2 static product list webpage</a></td>
  </tr>
  <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>"><%=application("itemListsFolder")%>/department_<i><b>xx</b></i>.asp files display lists of products that are in the same department. One product summary department static file is created for each department of products by putting together a series of individual product summary files.  <i><b>xx</b></i> = depID</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr><!-- gear/manufacturer_xx.asp -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("itemListsFolder")%>/manufacturer_<i><b>xx</b></i>.asp static files</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.createManufacturerListings.submit();" class="linkMed">Create the set of files</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" WIDTH="18" HEIGHT="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("itemListsFolder")%>/manufacturer_2.asp',600,800);" class="linkMed">View manufacturer #2 static product list webpage</a></td>
  </tr>
  <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>"><%=application("itemListsFolder")%>/manufacturer_<i><b>xx</b></i>.asp files display lists of products that are made by the same manufacturer. One product summary manufacturer static file is created for each manufacturer by putting together a series of individual product summary files.  <i><b>xx</b></i> = manID</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth+4%>" border="0" cellpadding="0" cellspacing="0">
  <tr class="heading2">
	<td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
    <td width="<%=tableWidth-245%>"><img src='../images/spacer.gif' width="<%=tableWidth-245%>" height="1"></td>
	<td width="225"><img src='../images/spacer.gif' width="225" height="1"></td>
  </tr>
  <tr class="heading2">
	<td colspan="<%=colSpan%>" height="22">Static detailed description files: <%=application("itemDisplayFolder")%>/ folder</td>
  </tr>
  <tr><!-- equipment/item_xx.asp -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("itemDisplayFolder")%>/item_<i><b>xx</b></i>.asp static files</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.updateDetailsSource.submit();" class="linkMed">Create the set of files</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" WIDTH="18" HEIGHT="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("itemDisplayFolder")%>/item_2.asp',600,800);" class="linkMed">View itemID #2 static product webpage</a></td>
  </tr>
  <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>">item_<i><b>xx</b></i>.asp files display all available information and the large product image for an item.  These pages are fully formatted all-html web pages and include the banner and navigation menu.  The pages use the .asp extension so the ssi/nav.asp navigation menu can be loaded as a server side include. Each item in the database has its own item_??.asp file for it and is a mirror of the page created by the cart_item_review.asp system.
    <br><img src='../images/nav_dot.gif' width="10" height="18">&nbsp;<a href="javascript:document.updateDetailsSource.sampleOnly.value='true';document.updateDetailsSource.submit();" class="linkMed">Create a product details sample</a></td>
  </tr>
  <tr>
    <td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
</table>
</center></div>

<div align="center"><center>
<table class="tableStyle2a" width="<%=tableWidth+4%>" border="0" cellpadding="0" cellspacing="0">
  <tr class="heading2">
	<td width="20"><img src='../images/spacer.gif' width="20" height="1"></td>
    <td width="<%=tableWidth-245%>"><img src='../images/spacer.gif' width="<%=tableWidth-245%>" height="1"></td>
	<td width="225"><img src='../images/spacer.gif' width="225" height="1"></td>
  </tr>
  <tr class="heading2">
	<td colspan="<%=colSpan%>" height="22">Miscellaneous website support files: <%=application("generatedFilesFolder")%>/ folder</td>
  </tr>
  <tr><!-- menu_cats.htm -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("generatedFilesFolder")%>/menu_cats.htm static file</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.createCategoryDropDown.submit();" class="linkMed">Create the file</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" width="18" height="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("generatedFilesFolder")%>/menu_cats.htm',120,300);" class="linkMed">View the file</a></td>
  </tr>
  <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>">The <%=application("generatedFilesFolder")%>/menu_cats.htm file is used display the 'Search by category' drop down menu.  It is created from the category table in the products.mdb database.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr><!-- menu_deps.htm -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("generatedFilesFolder")%>/menu_deps.htm static file</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.createDepartmentDropDown.submit();" class="linkMed">Create the file</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" width="18" height="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("generatedFilesFolder")%>/menu_deps.htm',120,300);" class="linkMed">View the file</a></td>
  </tr>
  <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>">The <%=application("generatedFilesFolder")%>/menu_deps.htm file is used display the 'Search by department' drop down menu.  It is created from the departments table in the products.mdb database.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
  <tr><!-- menu_mans.htm -->
	<td align="top" align="right"><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
	<td colspan="<%=colSpan-1%>"><b><%=application("generatedFilesFolder")%>/menu_mans.htm static file</b></td>
  </tr>
  <tr>
	<td></td>
	<td colspan="<%=colSpan-1%>" align="top"><img src="../images/system/icon_file_create.gif" width="18" height="18">&nbsp;<a href="javascript:document.createManDropDown.submit();" class="linkMed">Create the file</a>&nbsp;&nbsp;<img src="../images/system/icon_file_display.gif" width="18" height="18">&nbsp;<a href="javascript:openPopupWindow('../<%=application("generatedFilesFolder")%>/menu_mans.htm',120,300);" class="linkMed">View the file</a></td>
  </tr>
  <tr>
	<td align="right" valign="top">&nbsp;</td>
    <td colspan="<%=colSpan-1%>">The <%=application("generatedFilesFolder")%>/menu_mans.htm file is used display the 'Search by manufacturer' drop down menu.  It is created from the manufacturers table in the products.mdb database.</td>
  </tr>
  <tr>
	<td colspan="<%=colSpan%>">&nbsp;</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

<form method="post" action="tools_static.asp" id="createFeaturedListings" name="createFeaturedListings">
	<input type="hidden" name="task" value="createFeaturedListings">
</form>

<form method="post" action="tools_static.asp" id="createCatNavMenu" name="createCatNavMenu">
	<input type="hidden" name="task" value="createCatNavMenu">
</form>

<form method="post" action="tools_static.asp" id="createDepNavMenu" name="createDepNavMenu">
	<input type="hidden" name="task" value="createDepNavMenu">
</form>

<form method="post" action="tools_static.asp" id="updateDetailsSource" name="updateDetailsSource">
	<input type="hidden" name="task" value="updateDetailsSource">
	<input type="hidden" name="sampleOnly" value="false">
</form>

<form method="post" action="tools_static.asp" id="updateSummarySource" name="updateSummarySource">
	<input type="hidden" name="task" value="updateSummarySource">
	<input type="hidden" name="sampleOnly" value="false">
</form>

<form method="post" action="tools_static.asp" id="createProductsIndexList" name="createProductsIndexList">
	<input type="hidden" name="task" value="createProductsIndexList">
</form>

<form method="post" action="tools_static.asp" id="createCatIndex" name="createCatIndex">
	<input type="hidden" name="task" value="createCatIndex">
</form>

<form method="post" action="tools_static.asp" id="createDepIndex" name="createDepIndex">
	<input type="hidden" name="task" value="createDepIndex">
</form>

<form method="post" action="tools_static.asp" id="createManIndex" name="createManIndex">
	<input type="hidden" name="task" value="createManIndex">
</form>

<form method="post" action="tools_static.asp" id="createCategoryDropDown" name="createCategoryDropDown">
	<input type="hidden" name="task" value="createCategoryDropDown">
</form>

<form method="post" action="tools_static.asp" id="createDepartmentDropDown" name="createDepartmentDropDown">
	<input type="hidden" name="task" value="createDepartmentDropDown">
</form>

<form method="post" action="tools_static.asp" id="createManDropDown" name="createManDropDown">
	<input type="hidden" name="task" value="createManDropDown">
</form>

<form method="post" action="tools_static.asp" id="createCategoryListings" name="createCategoryListings">
	<input type="hidden" name="task" value="createCategoryListings">
</form>

<form method="post" action="tools_static.asp" id="createDepartmentListings" name="createDepartmentListings">
	<input type="hidden" name="task" value="createDepartmentListings">
</form>

<form method="post" action="tools_static.asp" id="createManufacturerListings" name="createManufacturerListings">
	<input type="hidden" name="task" value="createManufacturerListings">
</form>

</body>
</html>
