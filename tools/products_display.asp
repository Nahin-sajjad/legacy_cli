<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	menuName = "cart"
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_static.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual="/ssi/functions_formatting.asp"-->

<!--#include virtual='/ssi/functions_products.asp'-->
<!-- prepareTitle -->

<!--#include virtual='/ssi/functions_accounts.asp'-->
<!-- checkForDiscount -->

<%
'	+++++	Define page vars
	frameName = "products_display"
	pageSingle = "item"
	pageMultiple = "items"
	extraWidth = 12
	tableWidth = 680 - extraWidth
	colSpan = 3
	
	pageTitle = "" ' set later with category information
	basePageTitle = "<a href='" & productDisplayLink & "' class='linkHeading'>Products:</a>&nbsp;"
	
	addManNametoItemName = true	
	showCartLinks = true ' ssi/footer.asp

	yearFilter = ""
	yearFilterText = ""
	allOrders = true
	noProducts = false
	if Request.QueryString("noProducts") = "true" then noProducts = true
	
	msgCode = Request.QueryString("msgCode")
	if msgCode <> "" then noProducts = true ' Do not display product list
		
	set rsDB = Server.CreateObject("ADODB.Recordset")
	
'	+++++	Determine search state
	select case Request.QueryString("search")
		case "yes"
			Session("searchField") = Request.Form("searchField")' post form field
			Session("searchText") = Request.Form("searchText")' post form field
			if Request.QueryString("searchField") <> "" then Session("searchField") = Request.QueryString("searchField")
			if Request.QueryString("searchText") <> "" then Session("searchText") = Request.QueryString("searchText")
		case "hold"
			Session("searchField") = Session("searchField")
			Session("searchText") = Session("searchText")
		case else
			Session("searchField") = "featuredItem"
			Session("searchText") = ""
'			set rsDB = nothing
'			Response.Redirect("main.asp")
	end select
	
	if Request.QueryString("showLast") = "true" and Session("cartItem") > 0 then ' go to last item ordered category
		Session("searchField") = "catID"
		Session("searchText") = getCatID( Session("itemID" & Session("cartItem") ) )' 
	end if
			
'	+++++	Set up search criteria for SQL SELECT statement
	idSearch = false
	if Session("searchField") = "productSearch" and Session("searchText") = "" then Session("searchField") = "featuredItem"
	
	Session("searchText") = replace(Session("searchText"),"'","")' remove ' from SQL statement
	select case Session("searchField")
		case "productSearch"' used by search box on pages
			noSpacesSearchText = replace(Session("searchText")," ","")
			SQLsearch = " WHERE ((itemName LIKE ""%" & Session("searchText") & "%"") OR (itemName LIKE ""%" & noSpacesSearchText & "%"") OR (itemNum LIKE ""%" & Session("searchText") & "%"") OR (itemID LIKE ""%" & Session("searchText") & "%"" OR manName LIKE ""%" & Session("searchText") & "%"") OR ( description LIKE ""%" & Session("searchText") & "%"") OR (description LIKE ""%" & noSpacesSearchText & "%"") OR ( categoryName LIKE ""%" & Session("searchText") & "%"") OR ( categoryName LIKE ""%" & noSpacesSearchText & "%""))"
		'	if Session("searchText") = "" then SQLsearch = " WHERE itemID=0"' display featured items
			rCountText = "<!-!> containing the search phrase '" & Session("searchText") & "' on file."
			searchInfoText = "Search for '" & Session("searchText") & "'"
		case "itemName"
'			SQLsearch = " WHERE (itemName LIKE ""%" & Session("searchText") & "%"") OR (itemNum LIKE ""%" & Session("searchText") & "%"") OR (itemID LIKE ""%" & Session("searchText") & "%"" OR manName LIKE ""%" & Session("searchText") & "%"")"
			SQLsearch = " WHERE (itemName LIKE ""%" & Session("searchText") & "%"")"
			if Session("searchText") = "" then SQLsearch = " WHERE itemName=''"' do not search for '' - returns all records
			rCountText = "<!-!> with '" & Session("searchText") & "' in the item name on file."
			searchInfoText = "Search for products by item name"
		case "itemID"
			SQLsearch = " WHERE itemID LIKE ""%" & Session("searchText") & "%"""
			rCountText = "<!-!> with '" & Session("searchText") & "' as an item ID number on file."
			searchInfoText = "Search for products by item ID"
			idSearch = true
		case "manName"
			SQLsearch = " WHERE ( manName LIKE ""%" & Session("searchText") & "%"")"
			if Session("searchText") = "" then SQLsearch = " WHERE manName=''"' do not search for '' - returns all records
			rCountText = "<!-!> with '" & Session("searchText") & "' as the manufacturer on file."
			searchInfoText = "Search for products by manufacturer"
		case "manID"
			SQLsearch = " WHERE items.manID=" & Session("searchText")
			manName = getManufacturerName(Session("searchText"))
			rCountText = "<!-!> from the manufacturer " & lCase(manName)
			searchInfoText = manName'"Search for products by manufacturer " & manName
			idSearch = true
		case "catID"
			SQLsearch = " WHERE items.catID = " & Session("searchText")
		'	headingLink = productDisplayLink & "?search=yes&searchField=catID&searchText=" & Session("searchText")
			categoryName = getCategoryName(Session("searchText"))
			rCountText = "<!-!> in the " & lCase(categoryName) & " category"
			searchInfoText = categoryName'"Search for products by category " & categoryName
			idSearch = true
		case "depID"
			SQLsearch = " WHERE items.depID = " & Session("searchText")
		'	searchInfoText = getDepartmentName(Session("searchText"))
			depName = getDepartmentName(Session("searchText"))
			rCountText = "<!-!> from the department " & lCase(depName)
			searchInfoText = depName'"Search for products by department " & depName
			idSearch = true
		'	headingLink = productDisplayLink & "?search=yes&searchField=depID&searchText=" & Session("searchText")
		'	rCountText = "<!-!> in the " & lCase(departmentText) & " department."
		case "clearanceItem"
			SQLsearch = " WHERE items.clearanceItem = true"
			searchInfoText = "Items currently on sale"
			rCountText = "<!-!> currently on sale."
		case "featuredItem"
		'	SQLsearch = " WHERE items.featuredItem = true"
			SQLsearch = " WHERE itemID=0" ' default - use file system instead
			searchInfoText = "Featured items"
			rCountText = "<!-!> currently being featured."
		case "catName"
			SQLsearch = " WHERE categoryName LIKE ""%" & Session("searchText") & "%"""
			searchInfoText = "Search for products by category " & categoryName
			rCountText = "<!-!> in a category named '" & lCase(Session("searchText")) & "'."
		case else
			SQLsearch = " WHERE featuredItem = true"' display featured items by default
			SQLsearch = " WHERE itemID=0" ' default - use file system instead
			searchInfoText = "Featured items"
			rCountText = "<!-!> currently being featured."
			Session("searchField") = "featuredItem"
			allRecords = true
'			noProducts = true
	end select
	
	
	if idSearch then ' check that it is numeric
		if Session("searchText") = "" or not isNumeric(Session("searchText")) then
			SQLsearch = " WHERE featuredItem = true"' display featured items by default
			searchInfoText = "Featured items"
			rCountText = "<!-!> currently being featured."
		end if
	end if
	
'	+++++	Set up sort for SQL SELECT: ver 2.0 5/1/2005
'	+++++	SortBy may be set by search criteria for SQL SELECT statement setup
	if Request.QueryString("sortBy") <> "" then sortBy = Request.QueryString("sortBy")' check for a sort by re-direct
	if Request.form("sortBy") <> "" then sortBy = Request.form("sortBy") ' check to see if submited thru searchForm first

	lowHigh = Request.form("lowHigh")
	if lowHigh = "" then lowHigh = Request.QueryString("lowHigh")' check for a sort by re-direct
	if lowHigh = "" then lowHigh = "true"
	select case lowHigh
		case "true"
			sortOrder = "ASC"
		case "false"
			sortOrder = "DESC"
	end select
	
	select case sortBy
		case "itemName"
			orderBy = " ORDER BY itemName " & sortOrder & ", items.catID"
		case "itemRetailPrice"
			orderBy = " ORDER BY itemRetailPrice " & sortOrder & ", items.catID"
		case else
			orderBy = " ORDER BY manName, itemNum ASC"
	end select

'	++++++	Items per page system
	if isNumeric(Request.QueryString("pageNum")) and Request.QueryString("pageNum") <> "" then
		pageNum = cInt(Request.QueryString("pageNum"))
			else
			pageNum = 1
	end if

'	+++++	Set up <title> tag attributes
	productsTitleTag = prepareTitle(searchInfoText) '  ../ssi/functions_products
	productsMetaDescription = application("companyName") & " offers professional mountain rescue gear and backcountry search and rescue equipment for ski patrollers from Ortovox, Pieps, SOS, Nic-Impex, Kong, Anthron, Conterra, Voile, Edelrid, Yates and other quality gear manufacturers."
	productsMetaKeywords = prepareKeywords(productsTitleTag & "," & productsMetaDescription)' ../ssi/functions_products
	
	pageTitle = searchInfoText
	if noProducts then
		pageTitle = "Your source for professional mountain rescue gear"
	end if

%>

<html>
<head>
<title><%=application("baseTitle")%><%=productsTitleTag%></title>
<meta name='description' content='<%=productsMetaDescription%>'>
<meta name='keywords' content='<%=productsMetaKeywords%>'>

<script language='JavaScript'>
<!--
	
	function sortColumn( sortByField ) { // 1/20/2005 // functions_record_display
		if (document.searchForm.sortBy.value == sortByField ) {// sort by same column 
			if (document.searchForm.lowHigh.value == 'true' ) {
				document.searchForm.lowHigh.value = 'false';
				} else { document.searchForm.lowHigh.value = 'true'	}
			} else {// reset column sort to Ascending
				document.searchForm.lowHigh.value = 'true';
			}
		
		document.searchForm.sortBy.value = sortByField;
		document.searchForm.submit();
		}

//-->
</script>

<link rel='stylesheet' type='text/css' href='../styles.css'>

</head>

<body>

<!--#include virtual='/ssi/banner_cprc.asp'-->

<div align='center'><center>
<table class='tableStyle1m' width='<%=tableWidth+extraWidth%>' cellpadding='0' cellspacing='0'>
  <tr>
    <td align='left' height='24'><%=basePageTitle%><%=pageTitle%></td>
    <td align='right'><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<%
	if not noProducts then ' display items
		
'		Check for shipping discount
		shipDisplayDiscount = false
		shipDiscountPercent = 0
		shipDiscountName = ""
		colorCode = "000000"
		shipDiscountThreshold = 0
		activeRetail = false
		activePro = false
		activeInternational = false
'		shippingDiscountHtml = getShippingDiscountText() ' ../ssi/functions_accounts
		
'		Check for site-wide sale
		displayDiscount = false
		discountPercent = 0
		discountName = ""
		colorCode = "000000"
		discountDesc = ""
'		discountHtml = getDiscountText() '  ../ssi/functions_accounts
	
		block1Msg = ""
		if shippingDiscountHtml <> "" then block1Msg = block1Msg & shippingDiscountHtml
		if discountHtml <> "" then block1Msg = block1Msg & discountHtml
		
'		Site-wide sale or shipping discount message
'		block1Msg = "test message"
		msgTableWidth = tableWidth + extraWidth
		if block1Msg <> "" then ' add sale information
			discountBlockMsg = discountBlockMsg & "<table class='tableStyle2m' align='center' cellpadding='0' cellspacing='0' width='" & msgTableWidth & "'>" & chr(10)
			discountBlockMsg = discountBlockMsg & block1Msg & chr(10)
			discountBlockMsg = discountBlockMsg & "</table>" & chr(10)
		end if
		Response.Write(discountBlockMsg)
		
		SQL = "SELECT items.itemID, items.itemNum, items.itemName, items.itemStock, items.itemRetailPrice, items.itemPrice2, items.itemPrice3, items.itemPrice4, items.itemPrice5, items.clearancePrice, items.clearanceItem, items.description, items.shipCost, items.catID, items.itemWeight, items.itemWeightOzs, items.manPartNum, items.manID, category.categoryName, manufacturers.manName FROM ((items LEFT JOIN category ON category.catID=items.catID) LEFT JOIN manufacturers ON items.manID=manufacturers.manID) "
	'	SQL = "SELECT items.proPrice, items.itemID, items.itemNum, items.itemName, items.itemStock, items.itemRetailPrice, items.clearanceItem, items.clearancePrice, items.description, items.shipCost, items.catID, items.itemWeight, items.itemWeightOzs, items.manPartNum, items.manID, items.material, category.categoryName, manufacturers.manName FROM ((items LEFT JOIN category ON category.catID=items.catID) LEFT JOIN manufacturers ON items.manID=manufacturers.manID) LEFT JOIN suppliers ON items.supplierID=suppliers.supplierID"
'		SQL = SQL & SQLsearch & " AND (itemStock > 0 AND items.activeRecord=true AND manufacturers.activeRecord=true AND suppliers.activeRecord=true)" & orderBy
		SQL = SQL & SQLsearch & " AND (itemStock > 0 AND items.activeRecord=true)" & orderBy
	'	Response.Write("SQL=" & SQL)
	'	Response.Flush
		rCount = 0
		itemCount = 0
		rsDB.CursorLocation = 3
		rsDB.Open SQL, productsConn,1,1
		if not rsDB.EOF and not rsDB.BOF then ' products found
			rCount = rsDB.recordcount
	'		++++++	Items per page display
			if rCount > application("itemsPerPage") then rsDB.Move(((pageNum-1) * application("itemsPerPage")))' position cursor
			
			recordCountHtml = getRecordCountHtml(rCount,pageSingle,pageMultiple,rCountText,allOrders,productDisplayLink) '
			pageNumberInfo = getPageNumberInfo(rCount,application("itemsPerPage"),pageNum,productDisplayLink & "?search=hold") ' 
				
	'		sortOptionInfo =				  "  <tr>" & chr(10)
	'		sortOptionInfo = sortOptionInfo & "	   <td class='' colspan='" & colSpan & "'>"
	'		sortOptionInfo = sortOptionInfo & "Sort items by <a href=""javascript:sortColumn('itemName')"" class='linkMed'>name</a> or by <a href=""javascript:sortColumn('itemRetailPrice')"" class='linkMed'>price</a></td>"
	'		sortOptionInfo = sortOptionInfo & "  </tr>" & chr(10)
			
			sortOptionInfo = "<br>Sort items by <a href=""javascript:sortColumn('itemName')"" class='linkMed'>name</a> or by <a href=""javascript:sortColumn('itemRetailPrice')"" class='linkMed'>price</a>"
		
			recordInfoBlock = "<table class='tableStyle2m' align='center' cellpadding='0' cellspacing='0' width='100%'>" & chr(10)
			recordInfoBlock = recordInfoBlock & "  <tr><td>" & chr(10)
			recordInfoBlock = recordInfoBlock & recordCountHtml & pageNumberInfo & sortOptionInfo
			recordInfoBlock = recordInfoBlock & "  </td></tr>" & chr(10)
			recordInfoBlock = recordInfoBlock & "</table>" & chr(10)
			Response.Write(recordInfoBlock)
		
'			Loop through products
			set fs = CreateObject("Scripting.FileSystemObject")
			Do While Not rsDB.EOF
				itemID = rsDB("itemID")
					
			'	Get static item summary file
				serverFileName = server.MapPath("\" & application("generatedFilesFolder") & "\summary\summary_" & itemID & ".htm")
			'	Response.Write("<br>serverFileName = " & serverFileName)
				if fs.FileExists(serverFileName) then ' get file
					set f = fs.OpenTextFile(serverFileName, 1) ' for reading				
					itemSummaryHtml = f.readAll
					set f = nothing
					else
						itemSummaryHtml = itemID & " missing"
				end if
				if itemSummaryHtml = "" then itemSummaryHtml = itemID & " missing<br>"

				Response.Write(itemSummaryHtml)
	
				rsDB.MoveNext
				itemCount = itemCount + 1
				if itemCount => application("itemsPerPage") then exit do
  			Loop
			set fs = nothing
		end if
		rsDB.Close
		
		if Session("searchField") = "featuredItem" then
		'	Get static items_featured.htm file
			defaultDetailsHtml = ""'No featured listings found"
			set fs = CreateObject("Scripting.FileSystemObject")
			serverFileName = server.MapPath("\" & application("generatedFilesFolder") & "\items_featured.htm")
		'	Response.Write("<br>serverFileName = " & serverFileName)
			if fs.FileExists(serverFileName) then ' get file
				set f = fs.OpenTextFile(serverFileName, 1) ' for reading				
				featuredDetailsHtml = f.readAll
				set f = nothing
				else
					featuredDetailsHtml = defaultDetailsHtml
			end if
			set fs = nothing
			if featuredDetailsHtml = "" then featuredDetailsHtml = defaultDetailsHtml
			
			Response.Write(featuredDetailsHtml)
			
		end if
			
		Response.Write(recordInfoBlock)
		
'		leave this searchFormInfo as html so the sortBy and lowHigh values can be set
		
%>
		<form method='post' action='<%=frameName%>.asp?search=hold' id='searchForm' name='searchForm'>
			<input type='hidden' name='sortBy' value='<%=sortBy%>'>
			<input type='hidden' name='lowHigh' value='<%=lowHigh%>'>			
	    </form>
<%
	'	if rCount = 0 then Response.Write("<p>&nbsp;</p>")
		
	end if ' not noProducts
	
	set rsDB = nothing

	if noProducts then ' Display message page or welcome screen
%>
<div align="center"><center>
<table class='tableStyle2m' align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
   <!--begin inner frame open-->
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
	<!--end inner frame open-->
		<tr>
		  <td width='130'><img src='../images/spacer.gif' width='130' height='1'></td><!-- thumbnail -->
		  <td width='<%=tableWidth-210%>'><img src='../images/spacer.gif' width='<%=tableWidth-210%>' height='1'></td><!-- itemName, itemRetailPrice-->
		  <td width='80'><img src='../images/spacer.gif' width='80' height='1'></td><!-- Add to cart -->
		</tr>
<%	
		if msgCode <> "" then ' Use page as a message screen
			
	'		contactUsLink = "<br>&nbsp;<br>Please <a href='mailto:" & Application("adminEmail") & "' class='linkMed'>contact us</a>"
			contactUsLink = "<br>&nbsp;<br>Please <a href='../pages/contact_us.asp' class='linkMed'>contact us</a>"
			similarItemHtml = "" ' future html to populate a search box
	'		msgCode = 2 ' for testing
'			+++++	Prepare status message if needed
			select case msgCode
				case "0" ' cart_item_review.asp
					msgText = "An error occured because the item could not be found in the database.<br>The itemID#" & Request.QueryString("eCodeInfo") & " is valid."
				case "1" ' cart_item_review.asp
					msgText = "An error occured because the itemID# needed to display that item for you is not valid."
					msgText = msgText & contactUsLink & " if the problem persists."
				case "2" ' cart_item_review.asp - item in-active
					eCodeInfo = Request.QueryString("eCodeInfo")
					subItemName = "Item name unknown"
					subItemNum = "PS Item number unknown"
					if isNumeric(eCodeInfo) and eCodeInfo <> "" then
						subItemName = getItemName(eCodeInfo)
						subItemNum = getItemNum(eCodeInfo)
						else
							eCodeInfo = "(Unknown)"
					end if
					
					msgText = "The item you requested could not be found.  <br>It is no longer active and for sale on this site."
					msgText = msgText & "<br>&nbsp;<br>ID# " & eCodeInfo & " : " & subItemName & ", " & subItemNum
					msgText = msgText & contactUsLink & " if you would like to make arrangements for us to get this item for you."
					msgText = msgText & similarItemHtml
			'	case "3"
			'		msgText = "The new " & pageSingle & " has been added to the database <font color='#009900'>successfully</font>.<br>&nbsp;"
				case "4" ' cart_item_review.asp
					msgText = "The file <a href='..\" & application("itemDisplayFolder") & "\items_" & itemID & ".asp' class='linkMed'>..\" & application("itemDisplayFolder") & "\items_" & Request.QueryString("eCodeInfo") & ".asp</a> used to display this item could not be found.<br>The itemID#" & Request.QueryString("eCodeInfo") & " is valid."
				case else
					msgText = ""
			end select
			
			call displayMsg(msgText) ' functions_extras
  
			else  ' Use page as a welcome screen
%>	
				<tr>
				  <td class='fontLarge' colspan='<%=colSpan%>'>Welcome to <%=application("domainName")%>.<br>&nbsp;</td>
				</tr>
<%
		end if ' msgCode <> ""
%>
	</table>
	</td>
  </tr>
</table>
</center></div>

<!-- +++++	Display main screen info in addition to message or welcome -->
<!--		
<div align="center"><center>
<table class='tableStyle2m' align="center" border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td>
	<table class='fontMed' width="100%" border="0" cellpadding="0" cellspacing="0">
		<tr>
		  <td width='130'><img src='../images/spacer.gif' width='130' height='1'></td>
		  <td width='<%=tableWidth-210%>'><img src='../images/spacer.gif' width='<%=tableWidth-210%>' height='1'></td>
		  <td width='80'><img src='../images/spacer.gif' width='80' height='1'></td>
		</tr>

	</table>
	</td>
  </tr>
</table>
</center></div>
-->
<%
	end if ' noProducts
%>

<!--#include virtual='/ssi/footer.asp'-->

<img src='../images/spacer.gif' width='1' height='400'>

</body>
</html>