<%
'	<title>PS: 

'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com
'	Component version 3.0  2/20/2006

'	<!--#include virtual='/ssi/functions_static.asp'-->

'	Functions:
'	saveFileToServer()
'	findImageName()
'	createCatNavMenu()
'	createDepNavMenu()

'	getCategoryDropDownHtml()
'	getDepDropDownHtml()
'	getManDropDownHtml()

'	createCatIndexPage()
'	createDepIndexPage()
'	createManIndexPage()
'	createProductsIndexListPage()

'	getItemSourceHtml()
'	createFeaturedListingsFile()

'	getCategoryPageHtml()
'	getDepartmentPageHtml()
'	getManufacturerPageHtml()

'	getBlock1Title()
'	getFullPageHeadHtml()
'	getFullPageHtml()
'	getItemCountInfoHtml()
'	getItemSummaryList()

'	Subs:
	
	routineCount = 15 ' routines on admin/tools_static.asp page dim() must be here
	subExtraWidth = 12
	dim subMsgText()
	redim subMsgText(routineCount,2) ' 0=msgText,1=extraText,2=errorText

'	Include on gear/category_ , man_
	block1Script =				  "<script language='JavaScript'>" & chr(10)
	block1Script = block1Script & "<!--" & chr(10)
	block1Script = block1Script & "function sortColumn( sortByField ) { // 1/20/2005" & chr(10)
	block1Script = block1Script & "if (document.searchForm.sortBy.value == sortByField ) {// sort by same column " & chr(10)
	block1Script = block1Script & "if (document.searchForm.lowHigh.value == 'true' ) {" & chr(10)
	block1Script = block1Script & "document.searchForm.lowHigh.value = 'false';" & chr(10)
	block1Script = block1Script & "} else { document.searchForm.lowHigh.value = 'true'	}" & chr(10)
	block1Script = block1Script & "} else {// reset column sort to Ascending" & chr(10)
	block1Script = block1Script & "document.searchForm.lowHigh.value = 'true';" & chr(10)
	block1Script = block1Script & "}" & chr(10)
	block1Script = block1Script & "document.searchForm.sortBy.value = sortByField;" & chr(10)
	block1Script = block1Script & "document.searchForm.submit();" & chr(10)
	block1Script = block1Script & "}" & chr(10)
	block1Script = block1Script & "//-->" & chr(10)
	block1Script = block1Script & "</script>" & chr(10)
	
	searchFormInfo = "<form method='post' action='../" & application("cartFolder") & "/products_display.asp?search=hold' id='searchForm' name='searchForm'>" & chr(10)
	searchFormInfo = searchFormInfo & "<input type='hidden' name='sortBy' value=''>" & chr(10)
	searchFormInfo = searchFormInfo & "<input type='hidden' name='lowHigh' value=''>" & chr(10)
	searchFormInfo = searchFormInfo & "</form>" & chr(10)
	    
'	pageBannerHtml = "<!--#include virtual='/ssi/banner.asp'-->" & chr(10)
'	pageFooterHtml = "<!--#include virtual='/ssi/footer.asp' -->" & chr(10)
	
	basePageLink = "<a href='../" & application("cartFolder") & "/products_index.asp' class='linkHeading'>Products:</a>&nbsp;" ' basePageLink
	productDisplayLink = "../" & application("cartFolder") & "/products_display.asp"
		
	function saveFileToServer(subServerFileName,subFileData) ' 2/20/2006
		'on error resume next
		set subFS = CreateObject("Scripting.FileSystemObject")
		saveFileToServer = false
'		Response.Write("<br>subServerFileName=" & subServerFileName )
'		Response.Flush
		subFS.CreateTextFile subServerFileName
		set f = subFS.GetFile(subServerFileName)
		set ts = f.OpenAsTextStream(2,-2) ' If a file exists, overwrite it
		ts.WriteLine(subFileData) ' Write file in one shot
		ts.close
		set ts = nothing
		set f = nothing
		if subFS.FileExists(subServerFileName) then saveFileToServer = true
		set subFS = nothing
		'on error goto 0
	end function
	
	function findImageName(subServerFileName,subImageName) ' 2/20/2006
		set subFS = CreateObject("Scripting.FileSystemObject")
	'	Returns the individual image name (not server file )
	'	Will return an empty value ("") if no image is found
		findImageName = ""
	'	Look for an existing image
		if subFS.FileExists(subServerFileName & ".gif") then ' assign .gif extension to file name
			findImageName = subImageName & ".gif"
		end if
		
	'	Response.Write("<br>subServerFileName=" & subServerFileName )		
			
		if subFS.FileExists(subServerFileName & ".jpg") then ' assign .jpg extension to file name
			findImageName = subImageName & ".jpg"
		end if
		set subFS = nothing
	end function
	
	
	function createCatNavMenu()
		subTableWidth = 180
		subColSpan = 2
				
		block1Table =				"<table border='0' style='background-color: #ffffff' width='" & subTableWidth & "' cellpadding='0' cellspacing='0'>" & chr(10)
		block1Table = block1Table & "  <tr>" & chr(10)
		block1Table = block1Table & "    <td width='14'><img src='../images/spacer.gif' width='14' height='1'></td>" & chr(10)
		block1Table = block1Table & "    <td width='" & subTableWidth-14 & "'><img src='../images/spacer.gif' width='" & subTableWidth-14 & "' height='1'></td>" & chr(10)
		block1Table = block1Table & "  </tr>" & chr(10)
		block1TableEnd =			"</table>" & chr(10)
		block1data = ""
		itemCount = 0
		SQL = "SELECT category.catID, category.categoryName FROM category WHERE catID > 0 AND activeRecord=true ORDER BY categoryName"
	'	Response.write("SQL=" & SQL )
		rsDB.CursorLocation = 3
		rsDB.Open SQL, productsConn, 1,1
		if not rsDB.BOF and not rsDB.eof then ' record(s) found
			rCount = rsDB.recordCount
			navDotImageName = "nav_ol_dots_2.gif"
			
			do while not rsDB.eof
		
				categoryName = rsDB("categoryName")
				if isNull(categoryName) or categoryName = "" then categoryName = "* No name on file *"
				if len(categoryName) > 30 then categoryName = left(categoryName,30)
				
		'		categoryNameLink = "<a href='../" & application("cartFolder") & "/products_display.asp?search=yes&searchField=catID&searchText=" & rsDB("catID") & "' class='linkSmall'>" & categoryName & "</a>"
				categoryNameLink = "<a href='../" & application("itemListsFolder") & "/category_" & rsDB("catID") & ".asp' class='linkSmall'>" & categoryName & "</a>"

				block1data = block1data & "  <tr>" & chr(10)
				block1data = block1data & "    <td height='12' valign='bottom'><img src='../images/" & navDotImageName & "' width='14' height='12' border='0'></td>" & chr(10)
				block1data = block1data & "    <td>" & categoryNameLink & "</td>" & chr(10)
				block1data = block1data & "  </tr>" & chr(10)
						
				rsDB.MoveNext
				itemCount = itemCount + 1

				if itemCount+1 = rCount then navDotImageName = "nav_ol_dots_end_2.gif"
	  		Loop
	  		
	  		else ' no records found
				block1data = block1data & "  <tr class='fontMed'>" & chr(10)
				block1data = block1data & "    <td colspan='" & subColSpan & "'>No category records<br>could be found.</td>" & chr(10)
				block1data = block1data & "  </tr>" & chr(10)
		end if
		rsDB.Close

		block1Complete = block1Table & block1data & block1TableEnd
		
'		Save file
		serverFileName = server.MapPath("\" & application("generatedFilesFolder") & "\nav_cats.htm")
'		Response.Write("<br>serverFileName = " & serverFileName )
		if saveFileToServer(serverFileName,block1Complete) then ' true if saved
			createCatNavMenu = true
			else ' Not saved
				createCatNavMenu = false
		end if
	end function
	
	function createDepNavMenu()
		subTableWidth = 180
		subColSpan = 2
		block1Table =				"<table border='0' style='background-color: #ffffff' width='" & subTableWidth & "' cellpadding='0' cellspacing='0'>" & chr(10)
		block1Table = block1Table & "  <tr>" & chr(10)
		block1Table = block1Table & "    <td width='14'><img src='../images/spacer.gif' width='14' height='1'></td>" & chr(10)
		block1Table = block1Table & "    <td width='" & subTableWidth-14 & "'><img src='../images/spacer.gif' width='" & subTableWidth-14 & "' height='1'></td>" & chr(10)
		block1Table = block1Table & "  </tr>" & chr(10)
		block1TableEnd =			"</table>" & chr(10)
		block1data = ""
		
		itemCount = 0
		SQL = "SELECT departments.depID, departments.departmentName FROM departments WHERE depID > 0 AND activeRecord=true ORDER BY departmentName"
	'	Response.write("SQL=" & SQL )
		rsDB.CursorLocation = 3
		rsDB.Open SQL, productsConn, 1,1
		if not rsDB.BOF and not rsDB.eof then ' record(s) found
			rCount = rsDB.recordCount
			navDotImageName = "nav_ol_dots_2.gif"
			
			do while not rsDB.eof
				
				departmentName = rsDB("departmentName")
				if isNull(departmentName) or departmentName = "" then departmentName = "* No name on file *"
				if len(departmentName) > 30 then departmentName = left(departmentName,30)
				
	'			departmentNameLink = "<a href='../" & application("cartFolder") & "/products_display.asp?search=yes&searchField=catID&searchText=" & rsDB("depID") & "' class='linkSmall'>" & departmentName & "</a>"
				departmentNameLink = "<a href='../" & application("itemListsFolder") & "/department_" & rsDB("depID") & ".asp' class='linkSmall'>" & departmentName & "</a>"

				block1data = block1data & "  <tr>" & chr(10)
				block1data = block1data & "    <td height='12' valign='bottom'><img src='../images/" & navDotImageName & "' width='14' height='12' border='0'></td>" & chr(10)
				block1data = block1data & "    <td>" & departmentNameLink & "</td>" & chr(10)
				block1data = block1data & "  </tr>" & chr(10)
						
				rsDB.MoveNext
				itemCount = itemCount + 1

				if itemCount+1 = rCount then navDotImageName = "nav_ol_dots_end_2.gif"

	  		Loop
	  		
	  		else ' no records found
				block1data = block1data & "  <tr class='fontMed'>" & chr(10)
				block1data = block1data & "    <td colspan='" & subColSpan & "'>No department records<br>could be found.</td>" & chr(10)
				block1data = block1data & "  </tr>" & chr(10)
		end if
		rsDB.Close
		
		block1Complete = block1Table & block1data & block1TableEnd
					
	'	Save static file \nav_deps.htm
		serverFileName = server.MapPath("\" & application("generatedFilesFolder") & "\nav_deps.htm")
	'	Response.Write("<br>serverFileName = " & serverFileName )
		
		if saveFileToServer(serverFileName,block1Complete) then ' true if saved
			createDepNavMenu = true
			else ' Not saved
				createDepNavMenu = false
		end if	
	end function	
	
	
	function getCategoryDropDownHtml()
		rsDB.CursorLocation = 3
		rsDB.open "SELECT category.catID, category.categoryName FROM category WHERE activeRecord=true ORDER BY categoryName ASC", productsConn, 1, 1
		rCount = rsDB.RecordCount
		if not rsDB.bof and not rsDB.eof then ' records found, create html
			getCategoryDropDownHtml = "<input type='hidden' name='searchField' value='catID'>"
			getCategoryDropDownHtml = getCategoryDropDownHtml & "<select class='editFormSelectFieldFormat' name='searchText' onChange='this.form.submit();'>" & chr(10)
			getCategoryDropDownHtml = getCategoryDropDownHtml & "<option value=''>- Search By Category</option>" & chr(10)
			while not rsDB.eof ' loop through categories
				getCategoryDropDownHtml = getCategoryDropDownHtml & "<option value='" & rsDB("catID") & "'"
				if cStr(rsDB("catID")) = cStr(currentValue) then getCategoryDropDownHtml = getCategoryDropDownHtml & " selected"
				getCategoryDropDownHtml = getCategoryDropDownHtml & ">" & rsDB("categoryName") & "</option>" & chr(10)
				rsDB.MoveNext
			wend
			getCategoryDropDownHtml = getCategoryDropDownHtml & "</select>" & chr(10)
		end if
		rsDB.Close
		serverFileName = server.MapPath("/" & application("generatedFilesFolder")) & "\menu_cats.htm"' path and name on server
	end function
	
	function getDepDropDownHtml()
		rsDB.CursorLocation = 3
		rsDB.open "SELECT departments.depID, departments.departmentName FROM departments WHERE activeRecord=true ORDER BY departmentName ASC", productsConn, 1, 1
		rCount = rsDB.RecordCount
		if not rsDB.bof and not rsDB.eof then ' records found, create html
			getDepDropDownHtml = "<input type='hidden' name='searchField' value='depID'>"
			getDepDropDownHtml = getDepDropDownHtml & "<select class='editFormSelectFieldFormat' name='searchText' onChange='this.form.submit();'>" & chr(10)
			getDepDropDownHtml = getDepDropDownHtml & "<option value=''>- Search By Department</option>" & chr(10)
			while not rsDB.eof ' loop through categories
				getDepDropDownHtml = getDepDropDownHtml & "<option value='" & rsDB("depID") & "'"
				if cStr(rsDB("depID")) = cStr(currentValue) then getDepDropDownHtml = getDepDropDownHtml & " selected"
				getDepDropDownHtml = getDepDropDownHtml & ">" & rsDB("departmentName") & "</option>" & chr(10)
				rsDB.MoveNext
			wend
			getDepDropDownHtml = getDepDropDownHtml & "</select>" & chr(10)
		end if
		rsDB.Close
		serverFileName = server.MapPath("/" & application("generatedFilesFolder")) & "\menu_deps.htm"' path and name on server
	end function
	
	function getManDropDownHtml()
		rsDB.CursorLocation = 3
		rsDB.open "SELECT manufacturers.manID, manufacturers.manName FROM manufacturers WHERE activeRecord=true ORDER BY manName ASC", productsConn, 1, 1
		rCount = rsDB.RecordCount
		if not rsDB.bof and not rsDB.eof then ' records found, create html
			getManDropDownHtml = "<input type='hidden' name='searchField' value='manID'>"
			getManDropDownHtml = getManDropDownHtml & "<select class='editFormSelectFieldFormat' name='searchText' onChange='this.form.submit();'>" & chr(10)
			getManDropDownHtml = getManDropDownHtml & "<option value=''>- Search By Manufacturer</option>" & chr(10)
			while not rsDB.eof ' loop through categories
				getManDropDownHtml = getManDropDownHtml & "<option value='" & rsDB("manID") & "'"
				if cStr(rsDB("manID")) = cStr(currentValue) then getManDropDownHtml = getManDropDownHtml & " selected"
				getManDropDownHtml = getManDropDownHtml & ">" & rsDB("manName") & "</option>" & chr(10)
				rsDB.MoveNext
			wend
			getManDropDownHtml = getManDropDownHtml & "</select>" & chr(10)

		end if
		rsDB.Close
		serverFileName = server.MapPath("/" & application("generatedFilesFolder")) & "\menu_mans.htm"' path and name on server
	end function
	
	function createCatIndexPage()	
'		Substitute these fields when copying this routine
'		createCatIndex
'		category_index
'		category
'		categories
'		catID
'		categoryName
	
		subColSpan = 2
		subTableWidth = 530 - subExtraWidth
		
		productsMetaKeywords = "" ' will be set from categoryName fields
		
		SQL = "SELECT category.catID, category.categoryName, category.keywords, category.desc FROM category WHERE catID > 0 AND activeRecord=true ORDER BY categoryName"
'		Response.Write("SQL=" & SQL)		
		rsDB.CursorLocation = 3
		rsDB.open SQL, productsConn, 1, 1
		if not rsDB.bof and not rsDB.eof then
			set rsDB2 = Server.CreateObject("ADODB.Recordset")
			
			firstLetter = ""
	'		if not isNull(rsDB("categoryName")) then firstLetter = lCase(left(rsDB("categoryName"),1))
			
			block1Data = ""
			block1Data = block1Data & "  <tr>" & chr(10)
			block1Data = block1Data & "    <td valign='top'>"
			
			itemCount = 0
			rCount = rsDB.recordCount
			while not rsDB.eof
				catID = rsDB("catID")
				
				rsDB2.Open "SELECT COUNT(itemID) AS itemsInCatCount FROM items WHERE activeRecord=true AND catID=" & catID,productsConn,1,1
				if not rsDB2.BOF and not rsDB2.EOF then itemsInCatCount = rsDB2("itemsInCatCount")
				rsDB2.Close
				
				categoryName = rsDB("categoryName")
				if isNull(categoryName) then categoryName = ""
				
				newFirstLetter = lCase(left(categoryName,1))
				if newFirstLetter <> firstLetter then ' add a space
					block1Data = block1Data & "<img src='../images/spacer.gif' width='5' height='6'><br>" & chr(10)
					block1Data = block1Data & "<font class='tableHeading2'>&nbsp;" & uCase(newFirstLetter) & "<img src='../images/spacer.gif' width='" & (subTableWidth/2)-30 & "' height='12'></font><br>" & chr(10)
					firstLetter = newFirstLetter
				end if
				
				productsMetaKeywords = productsMetaKeywords & categoryName & ", "
				linkName = "../" & application("itemListsFolder") & "/category_" & catID & ".asp"
				block1Data = block1Data & "<img src='../images/nav_dot_td.gif' width='5' height='6'>&nbsp;<a href='" & linkName & "' class='tableLink'>" & categoryName & "</a><font class='fontSmall'>&nbsp;(" & itemsInCatCount & ")</font><br>" & chr(10)

				if itemCount+1 = cInt(rCount/2) then ' half way through, move to next column
					block1Data = block1Data & "    </td>" & chr(10)
					block1Data = block1Data & "    <td valign='top'>" & chr(10)
				end if
					
				itemCount = itemCount + 1
				rsDB.MoveNext
			wend
			
			block1Data = block1Data & "  </td></tr>" & chr(10)
			set rsDB2 = nothing
			
			else
				block1Data = block1Data & "  <tr>" & chr(10)
				block1Data = block1Data & "    <td colspan='" & subColSpan & "'>No categories found<br>&nbsp;</td>" & chr(10)
				block1Data = block1Data & "  </tr>" & chr(10)
		end if
		
		rsDB.close

'		Add table frame to block1Data
		block1Data = "<table class='tableStyle2m' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10) & block1Data
		block1Data = block1Data & "</table>" & chr(10)
		
		block1Heading =					"<table class='tableStyle2m' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10)
		block1Heading = block1Heading & "  <tr>" & chr(10)
		block1Heading = block1Heading & "    <td colspan='" & subColSpan & "'>" & application("companyName") & " has products organized into " & rCount & " specific categories.<br>Click on a category name to view a list of items in that category.</td>" & chr(10)
		block1Heading = block1Heading & "  </tr>" & chr(10)
		block1Heading = block1Heading & "</table>" & chr(10)
		
'		set up <head> tag attributes			
		productsTitleTag = application("baseTitle") & " " & prepareTitle(productsMetaKeywords)'  ../ssi/functions_products
		productsMetaKeywords = prepareKeywords(application("baseTitle") & "," & productsMetaKeywords)' ../ssi/functions_products
		productsMetaDescription = application("baseTitle") & " " & baseMetaDescription
		
		fullListingHtml = getBlock1Title("Product category list","") & block1Heading & block1Data
		fullPageHeadHtml = getFullPageHeadHtml(productsTitleTag,productsMetaDescription,productsMetaKeywords) ' functions_static
			
'		Add <html> <head> and ssi's to fullListingHtml to create full html page with banner and nav
		fullPageHtml = getFullPageHtml(fullPageHeadHtml,fullListingHtml,false) ' functions_static

'		Save file
		serverFileName = server.MapPath("\" & application("itemListsFolder") & "\category_index.asp")
'		Response.Write("<br>serverFileName = " & serverFileName )
		if saveFileToServer(serverFileName,fullPageHtml) then ' true if saved
'			Display response info on tools page
			subMsgText(12,0) = formatS(rCount,"category has","categories have") & " been added to the category_index.asp category list page <font color='#009900'>successfully</font>.<br>&nbsp;"
			subMsgText(12,0) = subMsgText(12,0) & "<img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("itemListsFolder") & "/category_index.asp',600,800);"" class='linkMed'>View the " & application("itemListsFolder") & "/category_index.asp webpage</a>"
			subMsgText(12,1) = "<br>&nbsp;<br>" & fullListingHtml
			else ' Not saved
				routineError = true
				subMsgText(12,2) = "The category_index.asp page <font color='#990000'>could not be saved</font>.<br>&nbsp;"
		end if	
	end function
	
	function createDepIndexPage()
		subColSpan = 2
		subTableWidth = 530 - subExtraWidth
		
		productsMetaKeywords = "" ' will be set from departmentName fields
		
		SQL = "SELECT departments.depID, departments.departmentName, departments.keywords, departments.desc FROM departments WHERE depID > 0 ORDER BY departmentName"
'		Response.Write("SQL=" & SQL)		
		rsDB.CursorLocation = 3
		rsDB.open SQL, productsConn, 1, 1
		if not rsDB.bof and not rsDB.eof then
			set rsDB2 = Server.CreateObject("ADODB.Recordset")
			firstLetter = ""
		
			block1Data = ""
			block1Data = block1Data & "  <tr>" & chr(10)
			block1Data = block1Data & "    <td valign='top'>"
			
			itemCount = 0
			rCount = rsDB.recordCount
			while not rsDB.eof
				depID = rsDB("depID")				
				
				productsMetaKeywords = productsMetaKeywords & departmentName & ", "
				linkName = "department_" & depID & ".asp"
				
				rsDB2.Open "SELECT COUNT(itemID) AS itemsInCatCount FROM items WHERE activeRecord=true AND depID=" & depID,productsConn,1,1
				if not rsDB2.BOF and not rsDB2.EOF then itemsInCatCount = rsDB2("itemsInCatCount")
				rsDB2.Close
				
				departmentName = rsDB("departmentName")
				if isNull(departmentName) then departmentName = ""
				
				newFirstLetter = lCase(left(departmentName,1))
				if newFirstLetter <> firstLetter then
		'			block1Data = block1Data & "<img src='../images/spacer.gif' width='5' height='6'><br>" & chr(10)
		'			block1Data = block1Data & "<font class='tableHeading2'>&nbsp;" & uCase(newFirstLetter) & "<img src='../images/spacer.gif' width='" & (subTableWidth/2)-30 & "' height='12'></font><br>" & chr(10)
					firstLetter = newFirstLetter
				end if
				
				productsMetaKeywords = productsMetaKeywords & departmentName & ", "
				linkName = "../" & application("itemListsFolder") & "/department_" & depID & ".asp"
				block1Data = block1Data & "<img src='../images/nav_dot_td.gif' width='5' height='6'>&nbsp;<a href='" & linkName & "' class='tableLink'>" & departmentName & "</a><font class='fontSmall'>&nbsp;(" & itemsInCatCount & ")</font><br>" & chr(10)

		'		if itemCount+1 = cInt(rCount/2) then ' half way through, move to next column
		'			block1Data = block1Data & "    </td>" & chr(10)
		'			block1Data = block1Data & "    <td valign='top'>" & chr(10)
		'		end if
					
				itemCount = itemCount + 1
				rsDB.MoveNext
			wend
			
			block1Data = block1Data & "  </td></tr>" & chr(10)
			set rsDB2 = nothing
			
			else
				block1Data = block1Data & "  <tr>" & chr(10)
				block1Data = block1Data & "    <td colspan='" & subColSpan & "'>No departments found<br>&nbsp;</td>" & chr(10)
				block1Data = block1Data & "  </tr>" & chr(10)
		end if
		
		rsDB.close

'		Add table frame to block1Data
		block1Data = "<table class='tableStyle2m' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10) & block1Data
		block1Data = block1Data & "</table>" & chr(10)
		
		block1Heading =					"<table class='tableStyle2m' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10)
		block1Heading = block1Heading & "  <tr>" & chr(10)
		block1Heading = block1Heading & "    <td colspan='" & subColSpan & "'> There are " & rCount & " departments to choose from at " & application("companyName") & ".<br>Click on a department name to view a list of items in that department.</td>" & chr(10)
		block1Heading = block1Heading & "  </tr>" & chr(10)
		block1Heading = block1Heading & "</table>" & chr(10)
		
'		set up <head> tag attributes			
		productsTitleTag = application("baseTitle") & " " & prepareTitle(productsMetaKeywords)'  ../ssi/functions_products
		productsMetaKeywords = prepareKeywords(application("baseTitle") & "," & productsMetaKeywords)' ../ssi/functions_products
		productsMetaDescription = application("baseTitle") & " " & baseMetaDescription
		
		fullListingHtml = getBlock1Title("Product department list","") & block1Heading & block1Data
		fullPageHeadHtml = getFullPageHeadHtml(productsTitleTag,productsMetaDescription,productsMetaKeywords) ' functions_static
			
'		Add <html> <head> and ssi's to fullListingHtml to create full html page with banner and nav
		fullPageHtml = getFullPageHtml(fullPageHeadHtml,fullListingHtml,true) ' functions_static

'		Save file
		serverFileName = server.MapPath("\" & application("itemListsFolder") & "\department_index.asp")
'		Response.Write("<br>serverFileName = " & serverFileName )
		if saveFileToServer(serverFileName,fullPageHtml) then ' true if saved
'			Display response info on tools page
			subMsgText(13,0) = formatS(rCount,"department has","departments have") & " been added to the department_index.asp department list page <font color='#009900'>successfully</font>.<br>&nbsp;"
			subMsgText(13,0) = subMsgText(13,0) & "<img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("itemListsFolder") & "/department_index.asp',600,800);"" class='linkMed'>View the " & application("itemListsFolder") & "/department_index.asp webpage</a>"
			subMsgText(13,1) = "<br>&nbsp;<br>" & fullListingHtml
			else ' Not saved 
				subMsgText(13,2) = "The department_index.asp page <font color='#990000'>could not be saved</font>.<br>&nbsp;"
		end if
	end function


	function createManIndexPage()	
		subColSpan = 2
		subTableWidth = 530 - subExtraWidth
		
		productsMetaKeywords = "" ' will be set from manName fields
		
		SQL = "SELECT manufacturers.manID, manufacturers.manName, manufacturers.keywords, manufacturers.desc FROM manufacturers WHERE manID > 0 AND activeRecord=true ORDER BY manName"
'		Response.Write("SQL=" & SQL)		
		rsDB.CursorLocation = 3
		rsDB.open SQL, productsConn, 1, 1
		if not rsDB.bof and not rsDB.eof then
			set rsDB2 = Server.CreateObject("ADODB.Recordset")
			
			firstLetter = ""
	'		if not isNull(rsDB("manName")) then firstLetter = lCase(left(rsDB("manName"),1))
			
			block1Data = ""
			block1Data = block1Data & "  <tr>" & chr(10)
			block1Data = block1Data & "    <td valign='top'>"
			
			itemCount = 0
			rCount = rsDB.recordCount
			while not rsDB.eof
				manID = rsDB("manID")
				
				rsDB2.Open "SELECT COUNT(itemID) AS itemsInCatCount FROM items WHERE activeRecord=true AND manID=" & manID,productsConn,1,1
				if not rsDB2.BOF and not rsDB2.EOF then itemsInCatCount = rsDB2("itemsInCatCount")
				rsDB2.Close
				
				manName = rsDB("manName")
				if isNull(manName) then manName = ""
				
				newFirstLetter = lCase(left(manName,1))
				if newFirstLetter <> firstLetter then ' add a space
					block1Data = block1Data & "<img src='../images/spacer.gif' width='5' height='6'><br>" & chr(10)
					block1Data = block1Data & "<font class='tableHeading2'>&nbsp;" & uCase(newFirstLetter) & "<img src='../images/spacer.gif' width='" & (subTableWidth/2)-30 & "' height='12'></font><br>" & chr(10)
					firstLetter = newFirstLetter
				end if
				
				productsMetaKeywords = productsMetaKeywords & manName & ", "
				linkName = "../" & application("itemListsFolder") & "/manufacturer_" & manID & ".asp"
				block1Data = block1Data & "<img src='../images/nav_dot_td.gif' width='5' height='6'>&nbsp;<a href='" & linkName & "' class='tableLink'>" & manName & "</a><font class='fontSmall'>&nbsp;(" & itemsInCatCount & ")</font><br>" & chr(10)

				if itemCount+1 = cInt(rCount/2) then ' half way through, move to next column
					block1Data = block1Data & "    </td>" & chr(10)
					block1Data = block1Data & "    <td valign='top'>" & chr(10)
				end if
					
				itemCount = itemCount + 1
				rsDB.MoveNext
			wend
			
			block1Data = block1Data & "  </td></tr>" & chr(10)
			set rsDB2 = nothing
			
			else
				block1Data = block1Data & "  <tr>" & chr(10)
				block1Data = block1Data & "    <td colspan='" & subColSpan & "'>No manufacturers found<br>&nbsp;</td>" & chr(10)
				block1Data = block1Data & "  </tr>" & chr(10)
		end if
		
		rsDB.close

'		Add table frame to block1Data
		block1Data = "<table class='tableStyle2m' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10) & block1Data
		block1Data = block1Data & "</table>" & chr(10)
		
		block1Heading =					"<table class='tableStyle2m' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10)
		block1Heading = block1Heading & "  <tr>" & chr(10)
		block1Heading = block1Heading & "    <td colspan='" & subColSpan & "'>" & application("companyName") & " provides products from " & rCount & " manufacturers.<br>Click on a manufacturer name to view a list of items from that manufacturer.</td>" & chr(10)
		block1Heading = block1Heading & "  </tr>" & chr(10)
		block1Heading = block1Heading & "</table>" & chr(10)
		
'		set up <head> tag attributes			
		productsTitleTag = application("baseTitle") & " " & prepareTitle(productsMetaKeywords)'  ../ssi/functions_products
		productsMetaKeywords = prepareKeywords(application("baseTitle") & "," & productsMetaKeywords)' ../ssi/functions_products
		productsMetaDescription = application("baseTitle") & " " & baseMetaDescription
		
		fullListingHtml = getBlock1Title("Product manufacturer list","") & block1Heading & block1Data
		fullPageHeadHtml = getFullPageHeadHtml(productsTitleTag,productsMetaDescription,productsMetaKeywords) ' functions_static
			
'		Add <html> <head> and ssi's to fullListingHtml to create full html page with banner and nav
		fullPageHtml = getFullPageHtml(fullPageHeadHtml,fullListingHtml,false) ' functions_static

'		Save file
		serverFileName = server.MapPath("\" & application("itemListsFolder") & "\manufacturer_index.asp")
'		Response.Write("<br>serverFileName = " & serverFileName )
		if saveFileToServer(serverFileName,fullPageHtml) then ' true if saved
'			Display response info on tools page
			subMsgText(14,0) = formatS(rCount,"manufacturer has","manufacturers have") & " been added to the manufacturer_index.asp manufacturer list page <font color='#009900'>successfully</font>.<br>&nbsp;"
			subMsgText(14,0) = subMsgText(14,0) & "<img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("itemListsFolder") & "/manufacturer_index.asp',600,800);"" class='linkMed'>View the " & application("itemListsFolder") & "/manufacturer_index.asp webpage</a>"
			subMsgText(14,1) = "<br>&nbsp;<br>" & fullListingHtml
			else ' Not saved 
				subMsgText(14,2) = "The manufacturer_index.asp page <font color='#990000'>could not be saved</font>.<br>&nbsp;"
		end if	
	end function
	
	function createProductsIndexListPage()
		subColSpan = 2
		subTableWidth = 530 - subExtraWidth
		
		productsMetaKeywords = "" ' will be set from itemName fields
		
		SQL = "SELECT items.itemID, items.itemName FROM products.items WHERE itemID > 0 AND activeRecord=1 ORDER BY itemName"
'		Response.Write("SQL=" & SQL)		
		rsDB.CursorLocation = 3
		rsDB.open SQL, productsConn, 1, 1
		if not rsDB.bof and not rsDB.eof then
			set rsDB2 = Server.CreateObject("ADODB.Recordset")
			
			firstLetter = ""
	'		if not isNull(rsDB("itemName")) then firstLetter = lCase(left(rsDB("itemName"),1))
			
			block1Data = ""
			block1Data = block1Data & "  <tr>" & chr(10)
			block1Data = block1Data & "    <td valign='top'>"
			
			itemCount = 0
			rCount = rsDB.recordCount
			while not rsDB.eof
				itemID = rsDB("itemID")
				
				itemName = rsDB("itemName")
				if isNull(itemName) then itemName = ""
				
				newFirstLetter = lCase(left(itemName,1))
				if newFirstLetter <> firstLetter then ' add a space
					block1Data = block1Data & "<img src='../images/spacer.gif' width='5' height='6'><br>" & chr(10)
					block1Data = block1Data & "<font class='tableHeading2'>&nbsp;" & uCase(newFirstLetter) & "<img src='../images/spacer.gif' width='" & (subTableWidth/2)-30 & "' height='12'></font><br>" & chr(10)
					firstLetter = newFirstLetter
				end if
				
				productsMetaKeywords = productsMetaKeywords & itemName & ", "
				linkName = "../" & application("itemDisplayFolder") & "/item_" & itemID & ".asp"
				block1Data = block1Data & "<img src='../images/nav_dot_td.gif' width='5' height='6'>&nbsp;<a href='" & linkName & "' class='tableLink'>" & itemName & "</a><br>" & chr(10)

				if itemCount+1 = cInt(rCount/2) then ' half way through, move to next column
					block1Data = block1Data & "    </td>" & chr(10)
					block1Data = block1Data & "    <td valign='top'>" & chr(10)
				end if
					
				itemCount = itemCount + 1
				rsDB.MoveNext
			wend
			
			block1Data = block1Data & "  </td></tr>" & chr(10)
			set rsDB2 = nothing
			
			else
				block1Data = block1Data & "  <tr>" & chr(10)
				block1Data = block1Data & "    <td colspan='" & subColSpan & "'>No items were found<br>&nbsp;</td>" & chr(10)
				block1Data = block1Data & "  </tr>" & chr(10)
		end if

		rsDB.close
		
'		Add table frame to block1Data
		block1Data = "<table class='tableStyle2m' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10) & block1Data
		block1Data = block1Data & "</table>" & chr(10)

		block1Heading =					"<table class='tableStyle2m' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10)
		block1Heading = block1Heading & "  <tr>" & chr(10)
		block1Heading = block1Heading & "    <td colspan='" & subColSpan & "'>" & application("companyName") & " features " & rCount & " products for sale through this website.<br>Click on an item name to view details for that product.</td>" & chr(10)
		block1Heading = block1Heading & "  </tr>" & chr(10)
		block1Heading = block1Heading & "</table>" & chr(10)

'		set up <head> tag attributes			
		productsTitleTag = application("baseTitle") & " " & prepareTitle(productsMetaKeywords)'  ../ssi/functions_products
		productsMetaKeywords = prepareKeywords(application("baseTitle") & "," & productsMetaKeywords)' ../ssi/functions_products
		productsMetaDescription = application("baseTitle") & " " & baseMetaDescription

		fullListingHtml = getBlock1Title("Products for ski patrol and mountain rescue professionals","") & block1Heading & block1Data
		fullPageHeadHtml = getFullPageHeadHtml(productsTitleTag,productsMetaDescription,productsMetaKeywords) ' functions_static

'		Add <html> <head> and ssi's to fullListingHtml to create full html page with banner and nav
		fullPageHtml = getFullPageHtml(fullPageHeadHtml,fullListingHtml,false) ' functions_static

'		Save file
		serverFileName = server.MapPath("\" & application("itemListsFolder") & "\products_index_list.asp")
'		Response.Write("<br>serverFileName = " & serverFileName )
		if saveFileToServer(serverFileName,fullPageHtml) then ' true if saved
			subMsgText(11,0) = formatS(rCount,"item has","items have") & " been added to the products_index_list.asp item list page <font color='#009900'>successfully</font>.<br>&nbsp;"
			subMsgText(11,0) = subMsgText(11,0) & "<img src='../images/system/icon_file_display.gif' width='18' height='18'>&nbsp;<a href=""javascript:openPopupWindow('../" & application("itemListsFolder") & "/products_index_list.asp',600,800);"" class='linkMed'>View the " & application("itemListsFolder") & "/products_index_list.asp webpage</a>"
			subMsgText(11,1) = "<br>&nbsp;<br>" & fullListingHtml
			else ' Not saved
				routineError = true
				subMsgText(11,2) = "The products_index_list.asp page <font color='#990000'>could not be saved</font>.<br>&nbsp;"
		end if
	end function
	
'	+++++	This function creates a text .htm file for a listing which displays
'			all available information for an item
'			The details or summary html can be created depending on the fullListing variable
	
	function getItemSourceHtml(subID,fullListing) ' true = details: false = summary
		subExtraWidth = 12
		subTableWidth = 530 - subExtraWidth

'		Main table layout
		detailsTableStart =	"<table class='tableStyleDetails' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10)
		summaryTableStart =	"<table class='tableStyleSummary' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10)
		block1TableEnd =	"</table>" & chr(10)
			
		navDot =  "<img src='../images/nav_dot_td.gif' width='10' height='18'>&nbsp;"
		spacerDiv = "<tr><td colspan='" & subColSpan & "'><img src='../images/spacer.gif' width='10' height='10'></td></tr>"
		
		set subFS = CreateObject("Scripting.FileSystemObject")
		
'		Load information variables
		itemID = subID ' for products
		catID = rsDB("catID")
		categoryName = rsDB("categoryName")
		activeRecord = CBool(rsDB("activeRecord")) '  in-active item
	
		itemNum = rsDB("itemNum")
		itemName = rsDB("itemName")
		itemStock = rsDB("itemStock")
		if application("stockSystem") = "noTrack" then itemStock = "&nbsp"

'		get item price - check if item is on clearance
	'	itemPrice = getPrice(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))'  ../ssi/functions_products
	'	priceToDisplay = getBothPricesText(rsDB("itemRetailPrice"),rsDB("clearanceItem"),rsDB("clearancePrice"),rsDB("proPrice"))'  ../ssi/functions_products
		itemPrice = 0
		if isNumeric(rsDB("itemRetailPrice")) and rsDB("itemRetailPrice") <> "" then itemPrice = rsDB("itemRetailPrice")
		priceToDisplay = currencyTest(itemPrice)
		 
		if isNull(rsDB("itemWeightOzs")) or not isNumeric(rsDB("itemWeightOzs")) then ' weight saved in grams
'			itemWeightText = rsDB("itemWeight") & " grams"
			itemWeight = rsDB("itemWeight") ' grams
			else ' ounces entered show in lbs
'				itemWeightText = round((rsDB("itemWeightOzs")/16),1) & " lbs."
				itemWeightOzs = rsDB("itemWeightOzs")
				if not isNull(itemWeightOzs) and itemWeightOzs > 0 then itemWeight = itemWeightOzs*28 ' convert ozs. to grams
		end if
		
'		Add US standard weight to itemWeightText
		itemWeightOzs = round(itemWeight/28,0) ' set itemWeightOzs also if only in grams
		if itemWeightOzs > 15 then ' display in lbs
			itemWeightText = round((itemWeightOzs/16),1) & " lbs."
			else ' display in ounces
				itemWeightText = itemWeightOzs & " ounces"
		end if

'		Add metric weight to itemWeightText		
		if itemWeight > 1000 then ' Use KB notation
			itemWeightText = itemWeightText & "&nbsp;(" & round(itemWeight/1000,1) & " KG)"
			else ' Use grams notation
				itemWeightText = itemWeightText & "&nbsp;(" & itemWeight & " grams)"
		end if
		
		materialText = "&nbsp"
	'	if not isNull(rsDB("material")) then materialText = rsDB("material")

		manID = rsDB("manID")
		manName = rsDB("manName")
		manNameText = "Unknown"
		if not isNull(manName) then manNameText = manName

		manNameLink = "<a class='linkMed' href='../" & application("itemListsFolder") & "/manufacturer_" & manID & ".asp'>" & manNameText & "</a>"
		manNameLinkSummary = "<a class='linkSmall' href='../" & application("itemListsFolder") & "/manufacturer_" & manID & ".asp'>" & manNameText & "</a>"

		manPartNum = rsDB("manPartNum")
		manPartNumText = "Unknown"
		if not isNull(rsDB("manPartNum")) then manPartNumText = manPartNum

		itemNumText = ""
		if not isNull(itemNum) then itemNumText = itemNum
		
		descriptionHtml = "&nbsp"
		if not isNull(rsDB("description")) then
		'	descriptionHtml = navDot & rsDB("description")
			descriptionHtml = rsDB("description")
			description = replace(rsDB("description"),"<br>"," ")
		end if

		descriptionHtml2 = "&nbsp"
		if not isNull(rsDB("description2")) then descriptionHtml2 = "<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;" & rsDB("description2")

		shipText = "&nbsp"
		if application("shippingSystem") = "flatFee" then
			shipText = "<br>plus&nbsp;" & currencyTest(rsDB("shipCost")) & " shipping and handling."
		end if

'		Set up <title> tag attributes
		productsTitleTag = prepareTitle(manName & " : " & itemName & " " & categoryName & " " & currencyTest(itemPrice) ) '  ../ssi/functions_products
		productsMetaDescription = prepareTitle(manName & " " & itemName & " " & categoryName & " : " & currencyTest(itemPrice) & " : " & description) '  ../ssi/functions_products
		productsMetaKeywords = prepareKeywords(manName & " " & itemName & " " & categoryName & " " & description)' ../ssi/functions_products

'		Set up main image		
		serverFileName = server.MapPath("/" & application("cartImagesFolder")) & "\image_" & itemID ' path and name on server
'		Response.Write("<br>serverFileName=" & serverFileName)
		imageName =  findImageName(serverFileName,"image_" & itemID) ' functions_static
		if imageName = "" then imageName = "<img src='../images/image_missing.gif' alt='" & productsTitleTag & " image missing'>"
		imageHtml = "<img src='../" & application("cartImagesFolder") & "/" & imageName & "' border='0' alt='" & productsTitleTag & "'>"

		pageTitle = "<a href='products_display.asp?search=yes&searchField=catID&searchText=" & catID & "' class='linkHeading'>" & categoryName & "</a>"
		categoryLink = "../" & application("itemListsFolder") & "/category_" & catID & ".asp" ' categoryLink
		previousItemUrl = "../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "&catID=" & catID & "&task=previousItem" ' previousItemUrl
		nextItemUrl = "../" & application("cartFolder") & "/cart_item_review.asp?itemID=" & itemID & "&catID=" & catID & "&task=nextItem" ' nextItemUrl
'		End information variable retreival

'		Set up html blocks used by both summary and details files
		cartFormHtml =				  "<form method='post' action='../" & application("cartFolder") & "/cart_item_add.asp?itemID=" & itemID & "' name='addItem'>" & chr(10)
		cartFormHtml = cartFormHtml & "<input type='hidden' name='thePrice' value='" & itemPrice & "'>" & chr(10)
		cartFormHtml = cartFormHtml & "<input type='hidden' name='itemNum' value='" & itemNum & "'>" & chr(10)
		
		if fullListing then ' create html for details
			subColSpan = 3
	
			block1Title = getBlock1Title(basePageLink,"<a href='" & categoryLink & "' class='linkHeading'>" & categoryName & "</a>")
	
'			manName & " " & itemName	
			block1Title2 =				  "<table class='tableStyle1mTop' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10)
		'	block1Title2 =				  "<table class='tableStyle1m' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10)
			block1Title2 = block1Title2 & "  <tr>" & chr(10)
		'	block1Title2 = block1Title2 & "    <td height='24' colspan='" & subColSpan & "'>" & manName & " " & itemName & "</td>" & chr(10)
		'	block1Title2 = block1Title2 & "    <td height='24' colspan='" & subColSpan & "'><a href='../" & application("itemListsFolder") & "/manufacturer_" & manID & ".asp' class='linkHeading'>" & manName & "</a> <a href='" & detailsUrl & "' class='linkHeading'>" & itemName & "</a></td>" & chr(10)
			block1Title2 = block1Title2 & "    <td height='24' colspan='" & subColSpan & "'><a href='../" & application("itemListsFolder") & "/manufacturer_" & manID & ".asp' class='linkHeading'>" & manName & "</a> " & itemName & "</td>" & chr(10)
			block1Title2 = block1Title2 & "  </tr>" & chr(10)
			block1Title2 = block1Title2 & "</table>" & chr(10)

			block1Spacers =					"  <tr>" & chr(10)
			block1Spacers = block1Spacers & "    <td width='210'><img src='../images/spacer.gif' width='210' height='1'></td><!-- thumbnail -->" & chr(10)
'			block1Spacers = block1Spacers & "    <td width='" & subTableWidth-210-180 & "'><img src='../images/spacer.gif' width='" & subTableWidth-210-180 & "' height='1'></td><!-- itemName, itemRetailPrice-->" & chr(10)
			block1Spacers = block1Spacers & "    <td><img src='../images/spacer.gif' width='10' height='1'></td><!-- itemName, itemRetailPrice-->" & chr(10)
			block1Spacers = block1Spacers & "    <td width='180'><img src='../images/spacer.gif' width='180' height='1'></td><!-- Add to cart -->" & chr(10)
			block1Spacers = block1Spacers & "  </tr>" & chr(10)

'			Item number, Order quantity
			block1Data =			  "  <tr>" & chr(10)
			block1Data = block1Data & "    <td colspan='" & subColSpan-1 & "'><b>Item number&nbsp;" & itemNum & "</b></td>" & chr(10)
			block1Data = block1Data & "    <td align='right'>Order quantity:&nbsp;<input type='text' style='background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 17px; width: 50px; border: #000000; border-style: solid; border-width: 1px;' value='1' name='quantity' size='6'></td>" & chr(10)
			block1Data = block1Data & "  </tr>" & chr(10)
			
'			Price, Add to cart link
			addToCartLink = "<b><font color='#990000'>This item is in-active and not for sale</font></b>"
			if activeRecord then
				addToCartLink = "<a href='javascript:document.addItem.submit();' onMouseOver='add.src=add_hover.src' onMouseOut=""add.src='../" & application("cartFolder") & "/images/cart/cart_add.gif'""><img name='add' src='../" & application("cartFolder") & "/images/cart/cart_add.gif' valign='bottom' border='0' alt='Add the " & Replace(itemName,chr(34),"-") & " to your shopping cart' width='170' height='20'></a>"
			end if

			block1Data = block1Data & "  <tr>" & chr(10)
			block1Data = block1Data & "    <td colspan='" & subColSpan-1 & "' height='22'>Price:&nbsp;" & priceToDisplay & shipText & "</td>" & chr(10)
			block1Data = block1Data & "    <td align='right'>" & addToCartLink & "</td>" & chr(10)
			block1Data = block1Data & "  </tr>" & chr(10)
			block1Data = block1Data & spacerDiv
			
'			Image and details table
			block1Data = block1Data & "  <tr>" & chr(10)
			block1Data = block1Data & "    <td valign='top'>" & imageHtml & "</td>" & chr(10)
			block1Data = block1Data & "    <td valign='top' colspan='" & subColSpan-1 & "'>" & chr(10)
			block1Data = block1Data & "    <table class='fontMed' style='padding-left: 4px; padding-right: 4px;background-color: #eeeeee; border: #999999 1px solid;' border='0' cellpadding='0' cellspacing='0' width='100%'>" & chr(10)
			block1Data = block1Data & "      <tr>" & chr(10)
			block1Data = block1Data & "        <td width='12'><img src='../images/spacer.gif' width='12' height='1'></td>" & chr(10)
			block1Data = block1Data & "        <td></td>" & chr(10)
			block1Data = block1Data & "        <td></td>" & chr(10)
			block1Data = block1Data & "      </tr>" & chr(10)
'			Weight
			block1Data = block1Data & "      <tr>" & chr(10)
			block1Data = block1Data & "        <td valign='top' align='left'>" & navDot & "</td>" & chr(10)
			block1Data = block1Data & "        <td align='left'>Weight:&nbsp;</td>" & chr(10)
			block1Data = block1Data & "        <td align='right'>" & itemWeightText & "</td>" & chr(10)
			block1Data = block1Data & "      </tr>" & chr(10)
			block1Data = block1Data & "      <tr><td valign='top' colspan='" & subColSpan & "' background='../images/spacer_dashed.gif' height='1'><img src='../images/spacer.gif' width='10' height='1'></td></tr>" & chr(10)
'			materialText
			block1Data = block1Data & "      <tr>" & chr(10)
			block1Data = block1Data & "        <td valign='top' align='left'>" & navDot & "</td>" & chr(10)
			block1Data = block1Data & "        <td align='left'>Material:&nbsp;</td>" & chr(10)
			block1Data = block1Data & "        <td align='right'>" & materialText & "</td>" & chr(10)
			block1Data = block1Data & "      </tr>" & chr(10)
			block1Data = block1Data & "      <tr><td valign='top' colspan='" & subColSpan & "' background='../images/spacer_dashed.gif' height='1'><img src='../images/spacer.gif' width='10' height='1'></td></tr>" & chr(10)
'			manNameLink
			block1Data = block1Data & "      <tr>" & chr(10)
			block1Data = block1Data & "        <td valign='top' align='left'>" & navDot & "</td>" & chr(10)
			block1Data = block1Data & "        <td align='left'>Manufacturer:&nbsp;</td>" & chr(10)
			block1Data = block1Data & "        <td align='right'>" & manNameLink & "</td>" & chr(10)
			block1Data = block1Data & "      </tr>" & chr(10)
			block1Data = block1Data & "      <tr><td valign='top' colspan='" & subColSpan & "' background='../images/spacer_dashed.gif' height='1'><img src='../images/spacer.gif' width='10' height='1'></td></tr>" & chr(10)
'			manPartNumText
			block1Data = block1Data & "      <tr>" & chr(10)
			block1Data = block1Data & "        <td valign='top' align='left'>" & navDot & "</td>" & chr(10)
			block1Data = block1Data & "        <td align='left'>Part #&nbsp;</td>" & chr(10)
			block1Data = block1Data & "        <td align='right'>" & manPartNumText & "</td>" & chr(10)
			block1Data = block1Data & "      </tr>" & chr(10)
			
			block1Data = block1Data & "    </table>" & chr(10)
			block1Data = block1Data & "    <table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='100%'>" & chr(10)

'			descriptionHtml
			block1Data = block1Data & "      <tr>" & chr(10)
			block1Data = block1Data & "        <td width='18' valign='top' align='right'>" & navDot & "</td>" & chr(10)
			block1Data = block1Data & "        <td valign='top' colspan='" & subColSpan-1 & "'>" & descriptionHtml & "</td>" & chr(10)
			block1Data = block1Data & "      </tr>" & chr(10)
			
			block1Data = block1Data & "    </table>" & chr(10)
			block1Data = block1Data & "    </td>" & chr(10)
			block1Data = block1Data & "  </tr>" & chr(10)
			
'			descriptionHtml2
			block1Data = block1Data & "  <tr>" & chr(10)
			block1Data = block1Data & "    <td valign='top' colspan='" & subColSpan & "'>" & descriptionHtml2 & "</td>" & chr(10)
			block1Data = block1Data & "  </tr>" & chr(10)

'			close table
			block1Data = block1Data & "  </table></td></tr>" & chr(10) ' inner frame
			block1Data = block1Data & "</table>" & chr(10)

			block2Data = block2Data & "</form>" & chr(10) ' cartFormHtml
			
'			Bottom window			
			block2Data =			  "<table class='tableStyle2m' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth & "'>" & chr(10)
			block2Data = block2Data & "  <tr><td><table class='fontMed' align='center' cellpadding='0' cellspacing='0' width='100%'>" & chr(10) ' inner frame
			block2Data = block2Data & "  <tr>" & chr(10)
			block2Data = block2Data & "    <td width='" & subTableWidth2 & "'><img src='../images/spacer.gif' width='" & subTableWidth & "' height='1'></td>" & chr(10)
			block2Data = block2Data & "  </tr>" & chr(10)

'			View all in category			
			block2Data = block2Data & "  <tr>" & chr(10)
			block2Data = block2Data & "    <td align='center' valign='top'><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & categoryLink & "' class='linkMed'>View all items in the " & categoryName & " category</a>&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'></td>" & chr(10)
			block2Data = block2Data & "  </tr>" & chr(10)

'			Previous / next item			
			block2Data = block2Data & "  <tr>" & chr(10)
			block2Data = block2Data & "    <td align='center' valign='top'><img src='../images/system/icon_arrow_left.gif'><img src='../images/system/icon_arrow_left.gif'>&nbsp;<a href='" & previousItemUrl & "' class='linkMed'>View the previous item in this category</a>&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;&nbsp;<a href='" & nextItemUrl & "' class='linkMed'>View the next item in this category</a>&nbsp;<img src='../images/system/icon_arrow_right.gif'><img src='../images/system/icon_arrow_right.gif'></td>" & chr(10)
			block2Data = block2Data & "  </tr>" & chr(10)
			block2Data = block2Data & "  </table></td></tr>" & chr(10) ' inner frame
			block2Data = block2Data & "</table>" & chr(10)
			
'			+++++	Assemble details block
			getItemSourceHtml = block1Title & discountBlockMsg & block1Title2 & detailsTableStart
			getItemSourceHtml = getItemSourceHtml & "  <tr><td><table class='fontMed' align='center' cellpadding='0' cellspacing='0' width='100%'>" & chr(10) ' inner frame
			getItemSourceHtml = getItemSourceHtml & block1Spacers & cartFormHtml & block1Data & block2Data

			else ' create html for summary
				subColSpan = 3
				
				addItemLink = "<a href='../" & application("cartFolder") & "/cart_item_add.asp?add=true&itemID=" & itemID & "&thePrice=" & itemPrice & "' class='summaryLink'>Buy this item</a>"
				detailsUrl = "../" & application("itemDisplayFolder") & "/item_" & itemID & ".asp"
				thumbnailHtml =  getImageHtml(itemID,"thumbnail_" & itemID,prepareTitle("View the " & itemName & " " & rsDB("categoryName") & " " & rsDB("description")),false) ' functions_products
				
				block1Title = "" ' not used
				
'				manName & " " & itemName	
				block1Title2 =				  "<table class='tableStyle1mTop' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10)
				block1Title2 = block1Title2 & "  <tr>" & chr(10)
				block1Title2 = block1Title2 & "    <td height='24' colspan='" & subColSpan & "'><a href='../" & application("itemListsFolder") & "/manufacturer_" & manID & ".asp' class='linkHeading'>" & manName & "</a> <a href='" & detailsUrl & "' class='linkHeading'>" & itemName & "</a></td>" & chr(10)
				block1Title2 = block1Title2 & "  </tr>" & chr(10)
				block1Title2 = block1Title2 & "</table>" & chr(10)

				block1Spacers =					"  <tr>" & chr(10)
				block1Spacers = block1Spacers & "    <td colspan='" & subColSpan & "' width='" & subTableWidth & "'><img src='../images/spacer.gif' width='" & subTableWidth & "' height='1'></td>" & chr(10)
				block1Spacers = block1Spacers & "  </tr>" & chr(10)

				block1Spacers = block1Spacers & "  <tr>" & chr(10)
'				block1Spacers = block1Spacers & "    <td width='" & subTableWidth-210-180 & "'><img src='../images/spacer.gif' width='" & subTableWidth-210-180 & "' height='1'></td><!-- itemName, itemRetailPrice-->" & chr(10)
				block1Spacers = block1Spacers & "    <td width='130'><img src='../images/spacer.gif' width='130' height='1'></td><!-- thumbnail -->" & chr(10)
	'			block1Spacers = block1Spacers & "    <td></td><!--  -->" & chr(10)
				block1Spacers = block1Spacers & "    <td width='" & subTableWidth-240-130 & "'><img src='../images/spacer.gif' width='" & subTableWidth-240-130 & "' height='1'></td><!-- itemName, itemRetailPrice-->" & chr(10)
				block1Spacers = block1Spacers & "    <td width='240'><img src='../images/spacer.gif' width='240' height='1'></td>" & chr(10)
				block1Spacers = block1Spacers & "  </tr>" & chr(10)

'				Thumbnail / more details / Weight table				
				block1Data =			  "  <tr>" & chr(10)
				block1Data = block1Data & "    <td rowspan='5' valign='top'>" & thumbnailHtml & "</td>" & chr(10)
				block1Data = block1Data & "    <td height='14'><img src='../images/nav_dot_summary.gif' width='10' height='12'>&nbsp;<b><a href='" & detailsUrl & "' class='summaryLink'>More details</a></b></td>" & chr(10)
				block1Data = block1Data & "    <td rowspan='3' align='right' valign='top'>" & chr(10)
				block1Data = block1Data & "    <table style='font-family: arial, helvetica; font-size: 10px; padding-left: 1px; padding-right: 1px; background-color: #eeeeee; border: #999999 1px solid;' border='0' cellpadding='0' cellspacing='0' width='240'>" & chr(10)
				block1Data = block1Data & "      <tr>" & chr(10)
				block1Data = block1Data & "        <td>Weight:&nbsp;</td>" & chr(10)
				block1Data = block1Data & "        <td align='right'>" & itemWeightText & "</td>" & chr(10)
				block1Data = block1Data & "      </tr>" & chr(10)

'				Material				
				block1Data = block1Data & "		 <tr>" & chr(10)
				block1Data = block1Data & "        <td height='14'>Material:&nbsp;</td>" & chr(10)
				block1Data = block1Data & "        <td align='right'>" & materialText & "</td>" & chr(10)
				block1Data = block1Data & "      </tr>" & chr(10)

'				Manufacturer
				block1Data = block1Data & "      <tr>" & chr(10)
				block1Data = block1Data & "        <td height='14'>Manufacturer:&nbsp;</td>" & chr(10)
				block1Data = block1Data & "        <td align='right'>" & manNameLinkSummary & "</td>" & chr(10)
				block1Data = block1Data & "      </tr>" & chr(10)

'				Item number
				block1Data = block1Data & "      <tr>" & chr(10)
				block1Data = block1Data & "        <td height='14'>Item number:&nbsp;</td>" & chr(10)
				block1Data = block1Data & "        <td align='right'><a href='" & detailsUrl & "' class='linkSmall'>" & itemNumText & "</a></td>" & chr(10)
				block1Data = block1Data & "      </tr>" & chr(10)

				block1Data = block1Data & "      </table>" & chr(10)
				block1Data = block1Data & "    </td>" & chr(10)
				block1Data = block1Data & "  </tr>" & chr(10)
				
'				Buy item		
				block1Data = block1Data & "  <tr>" & chr(10)
				block1Data = block1Data & "    <td height='14'><img src='../images/nav_dot_summary.gif' width='10' height='12'>&nbsp;<b>" & addItemLink & "</b></td>" & chr(10)
				block1Data = block1Data & "  </tr>" & chr(10)

'				priceToDisplay & shipText
				block1Data = block1Data & "  <tr>" & chr(10)
				block1Data = block1Data & "    <td valign='bottom'>" & priceToDisplay & shipText & "</td>" & chr(10)
				block1Data = block1Data & "  </tr>" & chr(10)

'				descriptionHtml
				block1Data = block1Data & "  <tr>" & chr(10)
				block1Data = block1Data & "    <td colspan='2'><img src='../images/spacer.gif' width='10' height='4'><br>" & descriptionHtml & "</td>" & chr(10)
				block1Data = block1Data & "  </tr>" & chr(10)

'				close table
				block1Data = block1Data & "  </table></td></tr>" & chr(10) ' inner frame
				block1Data = block1Data & "</table>" & chr(10)

				getItemSourceHtml = block1Title2 & summaryTableStart
				getItemSourceHtml = getItemSourceHtml & "  <tr><td><table class='fontSmall' align='center' cellpadding='0' cellspacing='0' width='100%'>" & chr(10) ' inner frame
				getItemSourceHtml = getItemSourceHtml & block1Spacers & block1Data
		end if

		set subFS = nothing
	end function

			
	function createFeaturedListingsFile(subCount)
		createFeaturedListingsFile = ""
		if subCount = "" or not isNumeric(subCount) then subCount = 1 ' default 2 listings
		
		set subFS = CreateObject("Scripting.FileSystemObject")
		
		SQL = "SELECT items.featuredItem, items.itemID FROM items WHERE featuredItem=true ORDER BY itemID"
'		Response.Write("<br>SQL=" & SQL)
		rsDB.CursorLocation = 3
		rsDB.Open SQL, productsConn, 1,1
		if not rsDB.bof and not rsDB.eof then ' records found
			itemCount = 0 ' add to array
			rCount = rsDB.recordCount ' only use 3
'			Response.Write("<br>rCount=" & rCount)
			dim fItems()
			redim fItems(rCount) ' itemID
			do while not rsDB.eof
				itemCount = itemCount + 1
				fItems(itemCount) = rsDB("itemID")
				rsDB.moveNext
			loop
			
			lowerbound = 1
			randomize()
			rndItemStart = Int((rCount - lowerbound + 1) * Rnd + lowerbound)
'			Response.Write("<br>rndItemStart=" & rndItemStart)
			
			itemPointer = rndItemStart
			for c = 1 to subCount
	'			+++++	Get featured listing summary .txt file
				ServerFileName = server.MapPath("/" & application("generatedFilesFolder")) & "/summary/summary_" & fItems(itemPointer) & ".htm"' path and name on server
	'			Response.Write("<br>serverFileName=" & serverFileName )
				if subFS.FileExists(serverFileName) then ' get file
					set f = subFS.OpenTextFile(serverFileName, 1) ' for reading				
					createFeaturedListingsFile = createFeaturedListingsFile & f.readAll ' & "<p>&nbsp;</p>"
					set f = nothing
				end if
				
				itemPointer = itemPointer + 1
				if itemPointer > rCount then itemPointer = 1 ' looped around
			next

'			+++++	Save items_featured.htm file
			featuredServerFileName = server.MapPath("/" & application("generatedFilesFolder") & "/items_featured.htm")' path and name on server
			call saveFileToServer(featuredServerFileName,createFeaturedListingsFile) ' functions_static - subFS must be set

		end if
		rsDB.close
		set subFS = nothing
		
	end function
	
	
	function getCategoryPageHtml(subID,subrCount) ' 2/8/2006
		localSearchFormInfo = replace(searchFormInfo,"?search=hold","?search=yes&searchField=catID&searchText=" & subID)
		
		subExtraWidth = 12
		subTableWidth = 530 - subExtraWidth
		subColSpan = 1

		SQL = "SELECT items.itemID, items.activeRecord FROM products.items INNER JOIN products.manufacturers ON items.manID=manufacturers.manID WHERE items.activeRecord=1 AND items.catID=" & subID & " ORDER BY manName, itemNum ASC"
'		Response.Write("<br>SQL=" & SQL)
		block1Data = getItemSummaryList(SQL) ' function_static
		rsDB.CursorLocation = 3
		rsDB.open SQL, productsConn,1,1
		if not rsDB.bof and not rsDB.eof then subrCount = rsDB.recordCount
		rsDB.close
		
'		+++++	Set up <title> tag attributes
		productsTitleTag = application("baseTitle") & " " & prepareTitle(categoryName & " " & keywords)'  ../ssi/functions_products
		productsMetaKeywords = prepareKeywords(application("baseTitle") & "," & categoryName & "," & keywords & "," & desc)' ../ssi/functions_products
		productsMetaDescription = application("baseTitle") & " " & categoryName & " Mountain rescue gear and backcountry equipment from quality manufacturers."
		if desc <> "" then productsMetaDescription = application("baseTitle") & " " & categoryName & " " & desc
			
'		Prepare record count and items on other page links	
		rCountText = "items in the " & categoryName & " category"
		recordCountHtml = getItemCountInfoHtml(subrCount,"Category","Categories",rCountText,productDisplayLink & "?search=yes&searchField=catID&searchText=" & subID)
		
		
		fullListingHtml = getBlock1Title(basePageLink,categoryName) & discountBlockMsg & recordCountHtml & block1Data & recordCountHtml & localSearchFormInfo
	
		fullPageHeadHtml = getFullPageHeadHtml(productsTitleTag,productsMetaDescription,productsMetaKeywords) ' functions_static
		fullPageHeadHtml = fullPageHeadHtml & block1Script ' jScript sortOrder()
			
'		Add <html> <head> and ssi's to fullListingHtml to create full html page with banner and nav
		getCategoryPageHtml = getFullPageHtml(fullPageHeadHtml,fullListingHtml,false) ' functions_static

	end function
	
	
	function getDepartmentPageHtml(subID,subrCount) ' 2/8/2006
		localSearchFormInfo = replace(searchFormInfo,"?search=hold","?search=yes&searchField=depID&searchText=" & subID)
		
		subExtraWidth = 12
		subTableWidth = 530 - subExtraWidth
		subColSpan = 1

		SQL = "SELECT items.itemID, items.activeRecord FROM products.items INNER JOIN products.manufacturers ON items.manID=manufacturers.manID WHERE items.activeRecord=1 AND items.depID=" & subID & " ORDER BY manName, itemNum ASC"
'		SQL = "SELECT items.itemID, items.activeRecord FROM items WHERE activeRecord=true AND depID=" & subID' & " AND activeRecord=true ORDER BY itemName"
'		Response.Write("<br>SQL=" & SQL)
		block1Data = getItemSummaryList(SQL) ' function_static
		rsDB.CursorLocation = 3
		rsDB.open SQL, productsConn,1,1
		if not rsDB.bof and not rsDB.eof then subrCount = rsDB.recordCount
		rsDB.close
		
'		+++++	Set up <title> tag attributes
		productsTitleTag = application("baseTitle") & " " & prepareTitle(departmentName & " " & keywords)'  ../ssi/functions_products
		productsMetaKeywords = prepareKeywords(application("baseTitle") & "," & departmentName & "," & keywords & "," & desc)' ../ssi/functions_products
		productsMetaDescription = application("baseTitle") & " " & departmentName & " Mountain rescue gear and backcountry equipment from quality manufacturers."
		if desc <> "" then productsMetaDescription = application("baseTitle") & " " & departmentName & " " & desc
	
'		Prepare record count and items on other page links	
		rCountText = "items from the department " & departmentName
		recordCountHtml = getItemCountInfoHtml(subrCount,"Department","Departments",rCountText,productDisplayLink & "?search=yes&searchField=depID&searchText=" & subID)
		
		fullListingHtml = getBlock1Title(basePageLink,departmentName)& discountBlockMsg & recordCountHtml & block1Data & recordCountHtml & localSearchFormInfo
	
		fullPageHeadHtml = getFullPageHeadHtml(productsTitleTag,productsMetaDescription,productsMetaKeywords) ' functions_static
		fullPageHeadHtml = fullPageHeadHtml & block1Script ' jScript sortOrder()
			
'		Add <html> <head> and ssi's to fullListingHtml to create full html page with banner and nav
		getDepartmentPageHtml = getFullPageHtml(fullPageHeadHtml,fullListingHtml,false) ' functions_static

	end function

	
	function getManufacturerPageHtml(subID,subrCount) ' 2/8/2006
		localSearchFormInfo = replace(searchFormInfo,"?search=hold","?search=yes&searchField=manID&searchText=" & subID)
		
		subExtraWidth = 12
		subTableWidth = 530 - subExtraWidth
		subColSpan = 1

		SQL = "SELECT items.itemID, items.activeRecord FROM products.items INNER JOIN products.manufacturers ON items.manID=manufacturers.manID WHERE items.activeRecord=1 AND items.manID=" & subID & " ORDER BY manName, itemNum ASC"
'		SQL = "SELECT items.itemID, items.activeRecord FROM items WHERE activeRecord=true AND manID=" & subID' & " AND activeRecord=true ORDER BY itemName"
'		Response.Write("<br>SQL=" & SQL)
		block1Data = getItemSummaryList(SQL) ' function_static
		rsDB.CursorLocation = 3
		rsDB.open SQL, productsConn,1,1
		if not rsDB.bof and not rsDB.eof then subrCount = rsDB.recordCount
		rsDB.close
		
'		+++++	Set up <title> tag attributes
		productsTitleTag = application("baseTitle") & " " & prepareTitle(manName & " " & keywords)'  ../ssi/functions_products
		productsMetaKeywords = prepareKeywords(application("baseTitle") & "," & manName & "," & keywords & "," & desc)' ../ssi/functions_products
		productsMetaDescription = application("baseTitle") & " " & manName & " Mountain rescue gear and backcountry equipment from quality manufacturers."
		if desc <> "" then productsMetaDescription = application("baseTitle") & " " & manName & " " & desc
			
'		Prepare record count and items on other page links	
		rCountText = "items from the manufacturer " & manName
		recordCountHtml = getItemCountInfoHtml(subrCount,"Manufacturer","Manufacturers",rCountText,productDisplayLink & "?search=yes&searchField=manID&searchText=" & subID)
		
		fullListingHtml = getBlock1Title(basePageLink,manName) & discountBlockMsg & recordCountHtml & block1Data & recordCountHtml & localSearchFormInfo
	
		fullPageHeadHtml = getFullPageHeadHtml(productsTitleTag,productsMetaDescription,productsMetaKeywords) ' functions_static
		fullPageHeadHtml = fullPageHeadHtml & block1Script ' jScript sortOrder()
			
'		Add <html> <head> and ssi's to fullListingHtml to create full html page with banner and nav
		getManufacturerPageHtml = getFullPageHtml(fullPageHeadHtml,fullListingHtml,false) ' functions_static

	end function

	
	function getBlock1Title(subLink1,subLink2) ' add basePageTitle and pageTitle
		getBlock1Title =				"<table class='tableStyle1m' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10)
		getBlock1Title = getBlock1Title & "  <tr>" & chr(10)
		getBlock1Title = getBlock1Title & "    <td height='24' colspan='" & subColSpan & "'>" & subLink1 & subLink2 & "</td>" & chr(10)
		getBlock1Title = getBlock1Title & "  </tr>" & chr(10)
		getBlock1Title = getBlock1Title & "</table>" & chr(10)
	end function
	
	function getFullPageHeadHtml(subTitleTag,subMetaDescription,subMetaKeywords)' add <html>, <head>, <title>, <meta's>, stylesheet, </head>, <body>
		getFullPageHeadHtml = "<html>" & chr(10) & "<head>" & chr(10) & "<title>" & subTitleTag & "</title>" & chr(10)
		getFullPageHeadHtml = getFullPageHeadHtml & "<meta name='description' content='" & subMetaDescription & "'>" & chr(10)
		getFullPageHeadHtml = getFullPageHeadHtml & "<meta name='keywords' content='" & subMetaKeywords & "'>" & chr(10)
		getFullPageHeadHtml = getFullPageHeadHtml & "<link rel='stylesheet' type='text/css' href='../styles.css'>" & chr(10)
		getFullPageHeadHtml = getFullPageHeadHtml & "</head>" & chr(10)
		getFullPageHeadHtml = getFullPageHeadHtml & "<body bgcolor='#FFFFFF' background='../images/background.gif' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>" & chr(10)
	end function
			
	function getFullPageHtml(subHead,subBody,subAddSpacer)
		getFullPageHtml = "<" & chr(37) & "Response.Buffer = true" & chr(37) & ">" & chr(10) ' allows ssi/nav.asp to run code
		getFullPageHtml = getFullPageHtml & subHead ' set earlier	
		getFullPageHtml = getFullPageHtml & "<!--#include virtual='/ssi/banner.asp'-->" & chr(10)
	'	getFullPageHtml = getFullPageHtml & searchFormInfo ' add form for item name and price sorting
		getFullPageHtml = getFullPageHtml & subBody ' add template info
		getFullPageHtml = getFullPageHtml & "<!--#include virtual='/ssi/footer.asp'-->" & chr(10)
		if subAddSpacer then getFullPageHtml = getFullPageHtml & "<img src='../images/spacer.gif' width='1' height='400'>" & chr(10)
		getFullPageHtml = getFullPageHtml & "</body></html>" & chr(10)
	end function
	
	function getItemCountInfoHtml(subrCount,subPageSingle,subPageMultiple,rCountText,subFrameName)
		subRecordCountHtml = getRecordCountHtml(subrCount,subPageSingle,subPageMultiple,rCountText,true,subFrameName) ' functions_formatting
		subPageNumberInfo = getPageNumberInfo(subrCount,application("itemsPerPage"),1,subFrameName)  ' functions_formatting

	'	subSortOptionInfo =						"  <tr>" & chr(10)
	'	subSortOptionInfo = subSortOptionInfo & "	   <td class='' colspan='" & colSpan & "'>"
	'	subSortOptionInfo = subSortOptionInfo & "Sort items by <a href=""javascript:sortColumn('itemName')"" class='linkMed'>name</a> or by <a href=""javascript:sortColumn('itemRetailPrice')"" class='linkMed'>price</a></td>"
	'	subSortOptionInfo = subSortOptionInfo & "  </tr>" & chr(10)
		
		subSortOptionInfo =	"<br>Sort items by <a href=""javascript:sortColumn('itemName')"" class='linkMed'>name</a> or by <a href=""javascript:sortColumn('itemRetailPrice')"" class='linkMed'>price</a>"
		
		getItemCountInfoHtml =						  "<table class='tableStyle2m' align='center' cellpadding='0' cellspacing='0' width='" & subTableWidth+subExtraWidth & "'>" & chr(10)
		getItemCountInfoHtml = getItemCountInfoHtml & "  <tr><td>" & chr(10)
		getItemCountInfoHtml = getItemCountInfoHtml & subRecordCountHtml & subPageNumberInfo & subSortOptionInfo & recordInfoBlockEnd
		getItemCountInfoHtml = getItemCountInfoHtml & "  </td></tr>" & chr(10)
		getItemCountInfoHtml = getItemCountInfoHtml & "</table>" & chr(10)
	end function
	
	
	function getItemSummaryList(subSQL)
		'on error resume next
		rsDB.Open subSQL, productsConn, 1, 1
				
		itemCount = 0
		getItemSummaryList = ""
		do while not rsDB.eof ' loop through items
			itemID = rsDB("itemID")
			serverFileName = server.MapPath("\" & application("generatedFilesFolder") & "\summary\summary_" & itemID & ".htm")
		'	Response.Write("<br>serverFileName = " & serverFileName)
			if fs.FileExists(serverFileName) then ' get file
				set f = fs.OpenTextFile(serverFileName, 1) ' for reading				
				itemSummaryHtml = f.readAll
				set f = nothing
				else
					itemSummaryHtml = itemID & " missing"
			end if
			if itemSummaryHtml = "" then itemSummaryHtml = "<br>" & itemID & " missing"
			
			if CBool(rsDB("activeRecord")) then
	'			Response.Write(itemSummaryHtml)
				getItemSummaryList = getItemSummaryList & itemSummaryHtml
				
				itemCount = itemCount + 1
				if itemCount => application("itemsPerPage") then exit do
			end if
			rsDB.moveNext
		loop
		rsDB.Close
		'on error goto 0
	end function
%>