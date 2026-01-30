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

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	pageSingle = "customer"
	pageMultiple = "customers"
	rCountText = "<!-!> on file."'	<!-!> is replaced on display
	frameName = "customers"
	tableWidth = 600
	colSpan = 9
	
	pageTitle = "Customer Management"
	SQLaccountType = " AND (accountType>0) "
	
'	+++++	Set up record count text
	if lcase(session("memberYear")) <> "all" then
	'	yearFilter = " AND (dateAdded >= #1/1/" & session("memberYear") & "# AND dateAdded <= #12/31/" & session("memberYear") & "#)"
		yearFilter = " AND (dateUpdated >= '" & session("memberYear") & "-01-01' AND dateUpdated <= '" & session("memberYear") & "-12-31')"
		yearFilterText = " from the year " & session("memberYear")
		else
			yearFilterText = " from all years"
	end if

'	+++++	Determine search state
	select case Request.QueryString("search")
		case "yes"
			Session("searchField") = Request.Form("searchField") ' look for form field first
			Session("searchText") = Request.Form("searchText") ' look for form field first
			if Request.QueryString("searchField") <> "" then Session("searchField") = Request.QueryString("searchField")
			if Request.QueryString("searchText") <> "" then Session("searchText") = Request.QueryString("searchText")
		case "hold"
			Session("searchField") = Session("searchField")
			Session("searchText") = Session("searchText")
		case else
			Session("searchField") = ""
			Session("searchText") = ""
	end select
	session("searchText") = trim(replace(Session("searchText"),chr(34),""))' remove " from SQL statement

'	+++++	Set up filter
	filterField = Request.Form("filterField")
	if Request.QueryString("filterField") <> "" then filterField = Request.QueryString("filterField")
	if filterField <> "" then ' filter selected - remove search fields
'		Session("searchField") = ""
'		Session("searchText") = ""
	end if	
	
	select case filterField
		case "1"
			SQLfilter = " AND accountType=1"
			filterText = "<br>Pro form applicant accounts only displayed."
			customerSearch1 = " selected"
		case "2"
			SQLfilter = " AND accountType=2"
			filterText = "<br>Request for quote only displayed."
			customerSearch2 = " selected"
		case "3"
			SQLfilter = " AND accountType=3"
			filterText = "<br>Retail customer accounts only displayed."
			customerSearch3 = " selected"
		case "4"
			SQLfilter = " AND accountType=4"
			filterText = "<br>Pro form customer accounts only displayed."
			customerSearch4 = " selected"
		case "5"
			SQLfilter = " AND accountType=5"
			filterText = "<br>Repeat retail customer accounts only displayed."
			customerSearch5 = " selected"
		case "6"
			SQLfilter = " AND accountType=6"
			filterText = "<br>Repeat pro form customer accounts only displayed."
			customerSearch6 = " selected"
		case "7"
			SQLfilter = " AND accountType=7"
			filterText = "<br>Preferred retail customer accounts only displayed."
			customerSearch7 = " selected"
		case "8"
			SQLfilter = " AND accountType=8"
			filterText = "<br>Preferred pro form customer accounts only displayed."
			customerSearch8 = " selected"
		case "all"
			SQLfilter = ""
	'		filterText = "<br>All orders displayed."
	'		allSearch = " selected"
			allRecords = true		
	end select
	
	if Session("searchText") <> "" and isNumeric(Session("searchText")) and Session("searchField") <> "year" then Session("searchField") = "accountID"
	
'	+++++	Set up search criteria for SQL SELECT statement
	select case Session("searchField")
		case "accountID"
		'	SQLsearch = " WHERE account.ID LIKE ""%" & Session("searchText") & "%"" AND activeRecord=true"
			SQLsearch = " WHERE account.ID=" & Session("searchText")'& " AND activeRecord=true"
			rCountText = "<!-!> with '" & Session("searchText") & "' as an account ID number on file."
			accountIDSearch = " selected"

		case "fullName"
			if inStr(Session("searchText")," ") > 1 then
				firstName = left(Session("searchText"),inStr(Session("searchText")," ")-1)
				lastName = mid(Session("searchText"),inStr(Session("searchText")," ")+1)
				SQLsearch = " WHERE (firstName LIKE ""%" & firstName & "%"" AND lastName LIKE ""%" & lastName & "%"")"' AND activeRecord=true"
				else
					SQLsearch = " WHERE (firstName LIKE ""%" & Session("searchText") & "%"" OR lastName LIKE ""%" & Session("searchText") & "%"" OR account.ID LIKE ""%" & Session("searchText") & "%"")"' AND activeRecord=true"
			end if
			rCountText = "<!-!> with '" & Session("searchText") & "' in the name on file."
			fullNameSearch = " selected"
			sortBy = "lastName"
			
		case "companyName"
			SQLsearch = " WHERE (companyName LIKE ""%" & Session("searchText") & "%"")"' AND activeRecord=true"
			rCountText = "<!-!> with '" & Session("searchText") & "' in the company name on file."
			companyNameSearch = " selected"
	'		sortBy = "lastName"
			
		case "email"
			SQLsearch = " WHERE email LIKE ""%" & Session("searchText") & "%"""' AND activeRecord=true"
			rCountText = "<!-!> with '" & Session("searchText") & "' in the email address on file."
			emailSearch = " selected"
			sortBy = "firstName"
			
'		case "retail"
'			SQLsearch = " WHERE accountType=3 OR accountType=5 OR accountType=7"' AND activeRecord=true"
'			rCountText = "<!-!> (Retail) on file."
'			franchiseSearch = " selected"
'			sortBy = "lastName"
			
'		case "proform"
'			SQLsearch = " WHERE accountType=4 OR accountType=6 OR accountType=8"' AND activeRecord=true"
'			rCountText = "<!-!> (Pro-Form) on file."
'			masterSearch = " selected"
'			sortBy = "lastName"
		
		case "city"
			SQLsearch = " WHERE billCity LIKE ""%" & Session("searchText") & "%"""' AND activeRecord=true"
			rCountText = "<!-!> in the city of '" & Session("searchText") & "' on file."
			citySearch = " selected"
			sortBy = "city"
			
		case "state"
			SQLsearch = " WHERE billState LIKE ""%" & Session("searchText") & "%"""' AND activeRecord=true"
			rCountText = "<!-!> in the state of '" & Session("searchText") & "' on file."
			stateSearch = " selected"
			sortBy = "state"
			
		case "phoneNum"
			SQLsearch = " WHERE phoneNum LIKE ""%" & Session("searchText") & "%"""' AND activeRecord=true"
			rCountText = "<!-!> with '" & Session("searchText") & "' in the phone number on file."
			phoneNumSearch = " selected"
			
		case "dateAdded"
			if isDate(Session("searchText")) then
				SQLsearch = " WHERE dateAdded='" & formatDate(Session("searchText")) & "'"' AND activeRecord=true"
				rCountText = "<!-!> added '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE account.ID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a proper date in the format month/day/year."
			end if	
			dateAddedSearch = " selected"
			
		case "dateUpdated"
			if isDate(Session("searchText")) then
				SQLsearch = " WHERE dateUpdated='" & formatDate(Session("searchText")) & "'"' AND activeRecord=true"
				rCountText = "<!-!> added '" & Session("searchText") & "' on file."
				else
					SQLsearch = " WHERE account.ID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Please enter a proper date in the format month/day/year."
			end if	
			dateUpdatedSearch = " selected"
			
		case "year"
			if isNumeric(Session("searchText")) then
				startDate = dateSerial(Session("searchText"),1,1)
				endDate = dateSerial(Session("searchText"),12,31)
				SQLsearch = " WHERE ( dateAdded BETWEEN '" & formatDate(startDate) & "' AND '" & formatDate(endDate) & "')"' AND activeRecord=true"
				rCountText = "<!-!> added in the year " & Session("searchText") & " on file."
				else
					SQLsearch = " WHERE account.ID=0"
					rCountText = "Error searching for '" & Session("searchText") & "'.  Enter a numeric year."
			end if	
			yearSearch = " selected"
			
		case "monthYear"
			if instr(Session("searchText"),"/") > 0 then
				theMonth = left(Session("searchText"),inStr(Session("searchText"),"/")-1)
				theYear = mid(Session("searchText"),inStrRev(Session("searchText"),"/")+1)
				if isNumeric(theMonth) and isNumeric(theYear) then
					startDate = dateSerial(theYear,theMonth,1)
					endDate = dateSerial(theYear,theMonth+1,1-1)
					SQLsearch = " WHERE ( dateAdded BETWEEN '" & formatDate(startDate) & "' AND '" & formatDate(endDate) & "')"' AND activeRecord=true"
					rCountText = "<!-!> added in " & monthName(theMonth) & " of " & theYear & " on file."
					else
						badSearch = true
				end if
				else
					badSearch = true
			end if
			if badSearch then
				SQLsearch = " WHERE account.ID=0"
				rCountText = "Error searching for '" & Session("searchText") & "'.  Enter a proper month/year as: 1/2001"
			end if			
			monthYearSearch = " selected"
		
		case "inActiveRecord" ' from tools.asp also
			SQLsearch = " WHERE account.activeRecord=false"
			rCountText = "<!-!> marked as in-active from all years on file."
			yearFilter = ""
			yearFilterText = " from all years"
			Session("searchText") = " " ' trick system to display results
			inActiveRecordSearch = " selected"
			
	'	case "oldAccountsNoOrders" ' from tools.asp
	'		SQLsearch = " WHERE dateAdded < #" & dateSerial(year(date),month(date())-2,day(date())) & "#"' AND orderID is null"
	'		rCountText = "<!-!> older than 60 days and have no orders from all years on file."
	'		yearFilter = ""
	'		yearFilterText = " from all years"
	'		Session("searchText") = " " ' trick system to display results
		
		case else
			SQLsearch = " WHERE account.ID > 0" & yearFilter' show all '  AND activeRecord=true
			rCountText = " <!-!>" & yearFilterText & " on file."
			allRecords = true
	end select

	if filterField <> "" then
	'	SQLsearch = SQLsearch & SQLfilter
		rCountText = rCountText & "<b>" & filterText & "</b>"
	'	else
	'		SQLsearch = SQLsearch & yearFilter
	end if
	
	if not allRecords and Session("searchText") = "" then SQLsearch = " WHERE ID=0"
		
'	+++++	Set up sort for SQL SELECT: ver 2.0 5/1/2005
'	+++++	SortBy may be set by search criteria for SQL SELECT statement setup
	if Request.QueryString("sortBy") <> "" then sortBy = Request.QueryString("sortBy")' check for a sort by re-direct
	if Request.form("sortBy") <> "" then sortBy = Request.form("sortBy") ' check to see if submited thru searchForm first

	lowHigh = Request.form("lowHigh")
	if lowHigh = "" then lowHigh = Request.QueryString("lowHigh") ' check for a sort by re-direct
	if lowHigh = "" then lowHigh = "true"
	select case lowHigh
		case "true"
			sortOrder = "ASC"
		case "false"
			sortOrder = "DESC"
	end select
	
	select case sortBy
		case "ID"
			orderBy = " ORDER BY account.ID " & sortOrder
		case "dateAdded"
			orderBy = " ORDER BY dateAdded " & sortOrder & ", account.ID " & sortOrder
		case "dateUpdated"
			orderBy = " ORDER BY dateUpdated " & sortOrder & ", account.ID " & sortOrder
		case "firstName"
			orderBy = " ORDER BY firstName " & sortOrder
		case "lastName"
			orderBy = " ORDER BY lastName " & sortOrder
		case "accountType"
			orderBy = " ORDER BY accountType " & sortOrder & ", dateUpdated"
		case "city"
			orderBy = " ORDER BY billCity " & sortOrder & ", dateUpdated DESC"
		case "state"
			orderBy = " ORDER BY billState " & sortOrder & ", dateUpdated DESC"
		case "phoneNum"
			orderBy = " ORDER BY phoneNum " & sortOrder
		case else
			orderBy = " ORDER BY dateUpdated DESC"
	end select

'	+++++	Prepare status message if needed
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

'	++++++	Items per page system
	if isNumeric(Request.QueryString("pageNum")) and Request.QueryString("pageNum") <> "" then
		pageNum = cInt(Request.QueryString("pageNum"))
			else
			pageNum = 1
	end if
	
	pageIconHtml = "<img src='../images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
	pageInfoNewHtml = "<a href='" & frameName & "_edit.asp?ID=0'><img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18' border='0'></a>&nbsp;<a href='" & frameName & "_edit.asp?ID=0' class='linkMed'>Add a new " & pageSingle & "</a>"
	pageInfoNewGLHtml = "<a href='leaders_edit.asp?ID=0'><img src='../images/system/icon_system_leaders_new.gif' width='18' height='18' border='0'></a>&nbsp;<a href='leaders_edit.asp?ID=0' class='linkMed'>Add a new group leader</a>"

%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel='stylesheet' href='../styles.css' type='text/css'>

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align='center'><center>
<table class='tableStyle2a' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
  <tr class='heading1'>
    <td class='tableStyle2aDiv' colspan='<%=colSpan-1%>' height='27'><%=pageTitle%></td>
    <td class='tableStyle2aDiv' align='right' valign='bottom'><%=pageIconHtml%></td>
  </tr>
  <tr>
    <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='<%=tableWidth%>' height='2'><br><%=pageInfoNewHtml%><br><%=pageInfoNewGLHtml%><br>&nbsp;</td>
  </tr>

<form method="post" action="<%=frameName%>_update.asp?task=remove" id="deleteForm" name="deleteForm">

<%	
  	call displayMsg(msgText) ' ../ssi/functions_record_display
  
	set rsDB = Server.CreateObject("ADODB.Recordset")	
	SQL = "SELECT account.ID, account.accountType, account.dateAdded, account.dateUpdated, account.activeRecord, account.firstName, account.lastName, account.email, accountInfo.billCity, accountInfo.billState, accountInfo.phoneNum FROM account LEFT JOIN accountInfo ON account.ID=accountInfo.ID"
	SQL = SQL & SQLsearch & " AND accountType=1 " & SQLfilter & orderBy
'	Response.Write("SQL=" & SQL )
	rCount = 0
	rsDB.CursorLocation = 3
	rsDB.Open SQL, recordsConn, 1,1
	if not rsDB.BOF AND not rsDB.EOF then ' record(s) found
		rCount = rsDB.recordcount
'		++++++	Items per page display
		if rCount > session("recordsPerPage") then rsDB.Move(((pageNum-1) * session("recordsPerPage")))' position cursor
%>
		<tr class='tableHeading2'>
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('dateUpdated')" class='tableHeadingLink'>Date<br>updated</a></td>
		  <td align='center' valign='bottom' height='18'><a href="javascript:sortColumn('ID')" class='tableHeadingLink'>Acc.<br>ID#</a></td>
		  <td width='20' align='center' valign='bottom'>&nbsp;</td>
		  <td align='left' valign='bottom'><a href="javascript:sortColumn('firstName')" class='tableHeadingLink'>First</a> / <a href="javascript:sortColumn('lastName')" class='tableHeadingLink'>last name</a></td><!--
		  <td align='left' valign='bottom'><a href="javascript:sortColumn('city')" class='tableHeadingLink'>City</a> / <a href="javascript:sortColumn('state')" class='tableHeadingLink'>state</a></td>-->
		  <td align='left' valign='bottom'><a href="javascript:sortColumn('accountType')" class='tableHeadingLink'>Account type</a></td>
		  <td align='center' valign='bottom'><a href="javascript:sortColumn('phoneNum')" class='tableHeadingLink'>Phone #</a></td>
		  <td width='20' align='center' valign='bottom'>&nbsp;</td>
		  <td width='20' align='center' valign='bottom'>&nbsp;</td>
		  <td>&nbsp;<!--helpIcon--></td>
		</tr>
<%
		call (hr) ' functions_record_display
		rowFormat = "tableFont"
		Do While Not rsDB.EOF
			ID = rsDB("ID")
			IDLink = "<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>" & ID & "</a>"
			
			dateAdded = setDate(rsDB("dateAdded"))' ../ssi/functions_products
			dateUpdated = setDate(rsDB("dateUpdated"))' ../ssi/functions_products
			
			firstName = rsDB("firstName")
			lastName = rsDB("lastName")
			if isNull(firstName) and isNull(lastName) then firstName = "No name on file"
			
			fullName = firstName & "&nbsp;" & lastName
			if sortBy = "lastName" then fullName = lastName & ", " & firstName
			if len(fullName) > 38 then fullName = left(fullName,37) & ".."
	'		if rsDB("accountType") = 4 or rsDB("accountType") = 6 or rsDB("accountType") = 8  then fullName = "<font color='#cc9933'>" & fullName & "</font>" ' pro form
			if not(CBool(rsDB("activeRecord"))) then fullName = "<strike>" & fullName & "</strike>"
			fullNameLink = "<a href='" & frameName & "_edit.asp?ID=" & ID & "' class='tableLink'>" & fullName & "</a>"
'
'			billCity = addSpace(rsDB("billCity"))
'			cityState = billCity
'			billState = rsDB("billState")
'			if not isNull(billState) then
'				cityState = billCity & ", " & left(billState,2)
'				if sortBy = "state" then
'					cityState = billState & ", " & billCity
'				end if
'			end if
			
			accountType = rsDB("accountType")
			accountTypeHtml = getAccountTypeText(accountType) ' functions_extras
						
			phoneNum = addSpace(rsDB("phoneNum")) ' ../ssi/functions_record_display - &nbsp;
			
			addOrderIconLink = "<a href='orders_edit.asp?orderID=0&ID=" & ID & "'><img src='../images/system/icon_system_orders_new.gif' width='18' height='18' border='0' alt='Add a new order'></a>"
			editRecordIconLink = "<a href='" & frameName & "_edit.asp?ID=" & ID & "'><img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18' border='0' alt='Edit " & pageSingle & "'></a>"

			emailLink = addSpace(rsDB("email"))' ../ssi/functions_record_display - &nbsp;
			if emailLink <> "&nbsp;" then emailLink = "<a href='mailto:" & emailLink & "?subject=" & Application("companyName") & "'><img src='../images/system/icon_envelope.gif' border='0' alt='Email " & firstName & " " & lastName & "'></a>"
			
			delLink = "<a href='javascript:addDel(" & ID & ")' onMouseOver='delHov(" & ID & ")' onMouseOut='delOut(" & ID & ")'><img src='../images/system/icon_delete.gif' name='del" & ID & "' width='20' height='20' border='0' alt='Select this " & pageSingle & " to be deleted'></a>"
			if not session("adminAccess") then delLink = "&nbsp;"
			if not CBool(rsDB("activeRecord")) then delLink = "&nbsp;"
				
			Response.Write("<tr class='" & rowFormat & "'>" & chr(10))
		'	Response.Write("<td align='right' height='22'>" & dateAdded & "&nbsp;</td>" & chr(10))
			Response.Write("<td align='right' height='22'>" & dateUpdated & "&nbsp;</td>" & chr(10))
			Response.Write("<td align='right'>" & IDLink & "&nbsp;</td>" & chr(10))
			Response.Write("<td>" & editRecordIconLink & "</td>" & chr(10))
			Response.Write("<td>" & fullNameLink & "</td>" & chr(10))
	'		Response.Write("<td>" & cityState & "</td>" & chr(10))
			Response.Write("<td>" & accountTypeHtml & "</td>" & chr(10))
			Response.Write("<td align='right'>" & phoneNum & "&nbsp;</td>" & chr(10))
			Response.Write("<td>" & addOrderIconLink & "</td>" & chr(10))
			Response.Write("<td>" & emailLink & "</td>" & chr(10))
			Response.Write("<td><input type='hidden' name='box" & ID & "' value='false'>" & delLink & "</td>" & chr(10))
			Response.Write("</tr>" & chr(10))
			
			if rowFormat = "tableFont" then
				rowFormat = "tableFont2"
				else
					rowFormat = "tableFont"
			end if
						
			rsDB.MoveNext
			itemCount = itemCount + 1
			if itemCount => session("recordsPerPage") then exit do
  		Loop
	end if
	rsDB.Close
	set rsDB = Nothing
	call (hr) ' functions_record_display
%>

</table>
</center></div>

<div align='center'><center>
<table class='fontMed' border='0' cellpadding='0' cellspacing='0' width='<%=tableWidth%>'>
<%
	colSpan = 1
	call showRecordCount(rCount,pageSingle,pageMultiple,rCountText,allRecords,frameName)' ../ssi/functions_record_display  6/11/2002
	
'	++++++	Items per page display
	if rCount > session("recordsPerPage") then
		call showPages(rCount,session("recordsPerPage"),pageNum,frameName) ' ../ssi/functions_record_display
	end if
%>
  <tr>
	<td align='right'>&nbsp;<a href="javascript:deleteSelected();" onMouseOver="sendHov();" onMouseOut="sendOut();"><img src='../images/spacer.gif' name="delSelected" width="100" height="22" border='0'></a></td>
  </tr>
		
  </form>
		
  <tr>
	<td height='22'>
	  <form method='post' action='<%=frameName%>.asp?search=yes' id='searchForm' name='searchForm'>
	  <input type='hidden' name='sortBy' value='<%=sortBy%>'>
	  <input type='hidden' name='lowHigh' value='<%=lowHigh%>'>&nbsp;Search:&nbsp;
	    <select class='selectFieldFormat' name='searchField' onChange='document.searchForm.searchText.focus();'>
		  <option value='select'>- Select a field</option>
		  <option value='accountID' <%=accountIDSearch%>>Customer ID#</option>
		  <option value='fullName' <%=fullNameSearch%>>Customer name</option>
		  <option value='companyName' <%=companyNameSearch%>>Company name</option>
		  <option value='email' <%=emailSearch%>>Email address</option><!--
		  <option value='retail' <%=retailSearch%>>Retail customers</option>
		  <option value='proform' <%=proformSearch%>>Pro-Form customers</option>-->
		  <option value='inActiveRecord' <%=inActiveRecordSearch%>>In-Active customers</option>
		  <option value='city' <%=citySearch%>>City</option>
		  <option value='state' <%=stateSearch%>>State</option>
		  <option value='phoneNum' <%=phoneNumSearch%>>Phone number</option>
		  <option value='dateAdded' <%=dateAddedSearch%>>Date customer added</option>
		  <option value='dateUpdated' <%=dateUpdatedSearch%>>Date customer record updated</option>
		  <option value='year' <%=yearSearch%>>Year customer added</option>
		  <option value='monthYear' <%=monthYearSearch%>>Month/year customer added</option>
		</select>&nbsp;for:&nbsp;<input class='searchTextFormat' name='searchText' size='12' value='<%=session("searchText")%>'>&nbsp;&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='javascript:document.searchForm.submit();' class='linkMed'>Do the search</a></td>
  </tr>
  <tr>
	<td height='22'>Filter by:&nbsp;
	    <select class='selectFieldFormat' name="filterField" onChange='document.searchForm.submit();'>
		  <option value="">- Select a filter</option>
		  <option value='1' <%=customerSearch1%>>Pro form applicant accounts</option>
		  <option value='2' <%=customerSearch2%>>Request for quotes</option>
		  <option value='3' <%=customerSearch3%>>Retail customer accounts</option>
		  <option value='4' <%=customerSearch4%>>Pro Form customer accounts</option>
		  <option value='5' <%=customerSearch5%>>Repeat retail customer accounts</option>
		  <option value='6' <%=customerSearch6%>>Repeat pro form customer accounts</option>
		  <option value='7' <%=customerSearch7%>>Preferred retail customer accounts</option>
		  <option value='8' <%=customerSearch8%>>Preferred pro form customer accounts</option>
		  <option value="all"<%=allSearch%>>Show all customers</option>
		</select>
	  </form></td>
  </tr>
  <tr>
	<td colspan='<%=colSpan%>'>&nbsp;</td>
  </tr>
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
