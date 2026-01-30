<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_static.asp'-->
<!--#include virtual='/ssi/functions_products.asp'-->
<!-- needed to create static files -->

<%
'	+++++	Define page vars
	frameName = "category"

	set rsDB = Server.CreateObject("ADODB.RecordSet")

	if Request.QueryString("task") = "remove" then ' remove selected record(s)
		set fs = CreateObject("Scripting.FileSystemObject")
		for c = 1 to Request.Form.Count
			ID = Request.Form.Item(c)
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0 then
		'		rsDB.Open "DELETE FROM category WHERE catID=" & ID, productsConn,0,1 ' delete 
				rsDB.Open "UPDATE category SET activeRecord=false WHERE catID=" & ID, productsConn,0,1 ' de-activate
				delCount = delCount + 1
				
'				Delete category display static page
				staticFileName = server.MapPath("/" & application("itemListsFolder")) & "category_" & ID & ".asp"
				if fs.FileExists(staticFileName) then fs.DeleteFile (staticFileName)
		
			end if
		next
		set rsDB = nothing
		set fs = nothing
		Response.Redirect( frameName & ".asp?msgCode=4&search=hold&delCount=" & delCount )
	end if ' task = "remove"

	ID = Request.QueryString("ID") ' 0 if a new record
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	
	activeRecord = checkNull(Request.Form("activeRecord"),"t/f")
	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	if isNull(dateAdded) then dateAdded = date()
	
	categoryName = checkNull(request.Form("categoryName"),100)
	
	keywords = checkNull(request.Form("keywords"),"memo") ' do not clip comments before using - clip before saving to the db
	desc = checkNull(request.Form("desc"),"memo") ' do not clip comments before using - clip before saving to the db

'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = "" ' multiple message system
	if len(request.Form("desc")) > 250 then
		eCode = eCode & "5" ' text too long
		eCodeInfo = len(request.Form("desc"))
	end if	
'	if notValid(desc,1) then eCode = eCode & "4"
	
	if len(request.Form("keywords")) > 200 then
		eCode = eCode & "3" ' text too long
		eCodeInfo = len(request.Form("keywords"))
	end if
'	if notValid(keywords,1) then eCode = eCode & "2"
	
	if notValid(categoryName,3) then eCode = eCode & "1"
'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++

'	save info to the database
	if eCode = "" then ' no errors
		if ID = 0 then ' new record
			newRecord = true
			rsDB.CursorLocation = 3
			rsDB.Open "category", productsConn, 1, 3 ' create a new record
			rsDB.Addnew
			fillDefaultValueTinyInt(rsDB)		
			rsDB("dateAdded") = date()
			rsDB.Update
			ID = rsDB("catID")
			rsDB.Close
		end if

'		update the record 
		rsDB.Open "SELECT category.* FROM category WHERE category.catID = " & ID, productsConn, 1, 3
		rsDB("activeRecord") = BoolToInt(activeRecord)
		rsDB("dateUpdated") = date()
		
		rsDB("categoryName") = categoryName
		rsDB("keywords") = checkNull(keywords,200) ' for search engines
		rsDB("desc") = checkNull(desc,250) ' for search engines

		rsDB.Update
		rsDB.Close	

'		if Session("searchField") = "" then
			Session("searchField") = "categoryName"
			Session("searchText") = categoryName
'		end if
		
'		+++++	Update static files
		recordID = ID
		set fs = CreateObject("Scripting.FileSystemObject")
		
		listingPageHtml = getCategoryPageHtml(recordID,0) ' functions_static
		if listingPageHtml <> "" then ' Save file to server
			counter = counter + 1	
			serverFileName = server.MapPath("/" & application("itemListsFolder") & "/category_" & recordID & ".asp")' path and name on server
'			Response.Write("<br>serverFileName=" & serverFileName)
			call saveFileToServer(serverFileName,listingPageHtml) ' true if saved
		end if
		
		call createCatIndexPage() ' category_index.asp
		
'		These routines change the categoryName		
		call createCatNavMenu() ' nav_cats.htm - functions_static
		dropDownHtml = getCategoryDropDownHtml() ' menu_cats.htm - functions_static
		if dropDownHtml <> "" then call saveFileToServer(serverFileName,dropDownHtml)

		set fs = nothing		
'		+++++	End Update static files

		set rsDB = Nothing
	
		if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&search=hold")' new record added
		Response.Redirect( frameName & ".asp?msgCode=2&search=hold")' record updated
		
		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body style='margin-top:10px;' background='../images/background.gif' onLoad='document.forms[0].submit();'>" & chr(10))
			Response.Write("<div align='center' style='background: url(../images/banner_admin.gif) no-repeat center top;'><br><img src='../images/spacer.gif' width='2' height='1000'></div>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?ID=" & ID & "&eCode=" & eCode & "' id='form1' name='form1'>" & chr(10))
			Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
			Response.Write("<input type='hidden' name='categoryName' value=""" & categoryName & """>" & chr(10))
			Response.Write("<input type='hidden' name='keywords' value=""" & request.Form("keywords") & """>" & chr(10))
			Response.Write("<input type='hidden' name='desc' value=""" & request.Form("desc") & """>" & chr(10))
			Response.Write("<noscript><input type='submit' class='submit' value='Validation error - Click here to return to the form' id='submit1' name='submit1'></noscript>" & chr(10))
			Response.Write("</form></body></html>" & chr(10))
			Response.flush
	end if ' eCode = 0
%>
	