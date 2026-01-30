<%
'	ver 6.0 8/26/4
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	<!--#include virtual='/ssi/functions_leads.asp'-->

'	Array for admin/tools_leads.asp & a/tools_leads_management.asp & reports_leads.asp
'	accountTypes:  0=??,1=customers,2=Certified Practitioners,3=seminar requests,4=book orders,
'	5=online ASI, 6=online OASI, 7=online ASSET, 8=group setup request
'	9 = Results Password Request
	accountTypeCount = 9 ' number of default accountType categories (Exclude custom emailer categories)
'	When adding or removing an account type update:
'	The accountTypeCount value
'	sub showAccountTypes() in functions_leads
'	sub accountTypes() in functions_extras
'	SQL on admin/recent.asp line ??? if the category should display on the recent leads list
'	Add/Remove accountType from mailingListCategories records.mdb table. 
'	The accountTypeCount should match the number of DEFAULT list categories in the mailingListCategories records.mdb table

	accountTypeLowerBound = 3
	accountTypeExclude = 0 '  - Exclude ???
	accountTypeExclude2 = 0 '  - Exclude ???
	
'	Functions & subs:
'	sub showAdmins()
'	sub checkDateField()
'	sub showContactMethods()
'	function getMonths()
'	sub showAccountTypes()

	sub showAdmins(fieldName, selectedAdmin) ' 12/10/2004
		if isNull(selectedAdmin) then selectedAdmin = 0
		if selectedAdmin = 0 or session("adminAccess") then ' no value selected - display drop down menu
			Response.Write("<select name='" & fieldName & "' class='editFormSelectFieldFormat'>" & chr(10))
			Response.Write("<option value=''>- Select an administrator</option>" & chr(10))

	'		SQL to display all admins for webMasterAccess and adminAccess - webMasterAccess=true or adminAccess=true
			SQL = "SELECT users.ID, users.firstName, users.lastName, users.adminAccess, users.webMasterAccess FROM admin.users"
	'		SQL to display only low level admins - webMasterAccess=false AND adminAccess=false
			if not session("webMasterAccess") and not session("adminAccess") then SQL = "SELECT users.ID, users.firstName, users.lastName, users.adminAccess, users.webMasterAccess FROM admin.users WHERE webMasterAccess=false AND adminAccess=false "
			
			listCounter = 1 ' position 0 in drop down array used by 'Select a ...'
			adminIDposition = 0
			rsDB.open SQL, adminConn, 0, 1
			while not rsDB.eof
				ID = rsDB("ID")
				firstName = rsDB("firstName")
				lastName = rsDB("lastName")
					
				Response.Write("<option value='" & ID & "'")' admin ID
				if cStr(selectedAdmin) = cStr(ID) then Response.Write(" selected")
				if cStr(session("adminID")) = cStr(ID) then adminIDposition = listCounter
				Response.Write(">" & firstName & " " & lastName & "</option>" & chr(10))
				
				listCounter = listCounter + 1
				rsDB.movenext
			wend
			rsDB.close
			Response.Write("</select>")' & chr(10))
			
			Response.Write("&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:setAdminSelect('" & fieldName & "'," & adminIDposition & ");"" class='linkMed'>Select yourself</a>" & chr(10))

			else ' value already selected - display info only and hidden form field
				userName = "N/A"
				rsDB.open "SELECT users.firstName, users.lastName FROM users WHERE ID=" & selectedAdmin, adminConn, 0, 1
				if not rsDB.bof and not rsDB.eof then userName = rsDB("firstName") & "&nbsp;" & rsDB("lastName")
				rsDB.close
			
				Response.Write(userName & chr(10))
				Response.Write("<input type='hidden' name='" & fieldName & "' value='" & selectedAdmin & "'>" & chr(10))
		end if
	end sub
	
	sub checkDateField(fieldName, theDate) ' 12/10/2004
		if not isDate(theDate) then theDate = null
		if isNull(theDate) or session("adminAccess") then ' no value selected or mid/webmaster admin logged in
			Response.Write("<input type='text' class='editFormTextFormat' size='8' maxlength='10' name='" & fieldName & "' value='" & setDateV2(theDate) & "'>")
			Response.Write("&nbsp;<img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href=""javascript:setTodaysDate('" & fieldName & "');"" class='linkMed'>Enter todays date</a>" & chr(10))
			else ' value already selected - display info only and hidden form field
				Response.Write(theDate & chr(10))
				Response.Write("<input type='hidden' name='" & fieldName & "' value='" & setDateV2(theDate) & "'>" & chr(10))
		end if
	end sub


	sub showContactMethods(fieldName, selectedMethod) ' 12/10/2004
		if isNull(selectedMethod) then selectedMethod = 0
		if selectedMethod = 0 or session("adminAccess") then ' no value selected or mid/webmaster admin logged in
			Response.Write("<select name='" & fieldName & "' class='editFormSelectFieldFormat'>" & chr(10))
			Response.Write("<option value=''>- Select a method</option>" & chr(10))
					
			Response.Write("<option value='1'")
			if cStr(selectedMethod) = "1" then Response.Write(" selected")
			Response.Write(">By email</option>" & chr(10))
		
			Response.Write("<option value='2'")
			if cStr(selectedMethod) = "2" then Response.Write(" selected")
			Response.Write(">By phone</option>" & chr(10))
		
			Response.Write("<option value='3'")
			if cStr(selectedMethod) = "3" then Response.Write(" selected")
			Response.Write(">By regular mail</option>" & chr(10))
				
			Response.Write("</select>" & chr(10))
			else ' value already selected - display info only and hidden form field
				select case selectedMethod
					case "1"
						theMethod = "By email"
					case "2"
						theMethod = "By phone"
					case "3"
						theMethod = "By regular mail"
				end select
				
				Response.Write(theMethod & chr(10))
				Response.Write("<input type='hidden' name='" & fieldName & "' value='" & selectedMethod & "'>" & chr(10))
		end if
	end sub
	
	function getMonths(fieldName,selectedField) ' 4/29/5
		if selectedField = "" or isNull(selectedField) then selectedField = 0
		selectedField = cInt(selectedField)

		getMonths = "<select class='editFormSelectFieldFormat' name='" & fieldName & "'>" ' & chr(10)
		getMonths = getMonths & "<option value=''>- Month</option>" ' & chr(10)
	
		for c = 1 to 12			
			getMonths = getMonths & "<option value='" & c & "'"
			if c = selectedField then getMonths = getMonths & " selected"
			getMonths = getMonths & ">" & monthName(c) & "</option>" ' & chr(10)
		next
		
		getMonths = getMonths & "</select>" ' & chr(10))
	end function	
	
	sub showAccountTypes(fieldName, currentValue, showDropDown) ' 5/12/2006
		if isNull(currentValue) or currentValue = "" then currentValue = 0
		
		dim optionSelect()
		redim optionSelect(accountTypeCount) ' set at top of functions_leads.asp
		
		if isNumeric(currentValue) and currentValue <> "" and currentValue <> -1 then optionSelect(currentValue) = " selected"
		if currentValue = "" then currentValue = -1
			
		if showDropDown or session("webMasterAccess") then ' showDropDown=true or webmaster admin logged in
			Response.Write("<select class='editFormSelectFieldFormat' name='" & fieldName & "'>" & chr(10))
			Response.Write("<option value=''>- Select an account type</option>" & chr(10))

			if currentValue = 0 then Response.Write("<option value='0'" & optionSelect(0) & ">Deleted account")
			if session("webMasterAccess") then Response.Write("<option value='1'" & optionSelect(1) & ">Customers</option>")
			if session("webMasterAccess") then Response.Write("<option value='2'" & optionSelect(2) & ">Group Leaders</option>")
			Response.Write("<option value='3'" & optionSelect(3) & ">Seminar Requests</option>")
			Response.Write("<option value='4'" & optionSelect(4) & ">Book Orders</option>")
			Response.Write("<option value='5'" & optionSelect(5) & ">Online ASI</option>")
			Response.Write("<option value='6'" & optionSelect(6) & ">Online OASI</option>")
			Response.Write("<option value='7'" & optionSelect(7) & ">Online ASSET</option>")
			Response.Write("<option value='8'" & optionSelect(8) & ">Group Setup Request</option>")
			Response.Write("<option value='9'" & optionSelect(9) & ">Results Password Request</option>")
			Response.Write("</select>" & chr(10))
			
			else ' value already selected - display info only and hidden form field
				theMethod = getAccountTypeText(currentValue)
				Response.Write(theMethod & chr(10))
				Response.Write("<input type='hidden' name='" & fieldName & "' value='" & currentValue & "'>" & chr(10))
		end if
	end sub	
%>