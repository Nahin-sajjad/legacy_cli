<%
'	Version 1.1 : 12/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
	if not session("webmasterAccess") then Response.Redirect("keywords.asp")
	if not session("adminAccess") then Response.Redirect("../admin/login.asp?task=logout")
'	if not session("passAccess") then Response.Redirect("../admin/login.asp?task=logout")

%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	
'	+++++	Define page vars
	frameName = "keywords"
	
	set rsDB = Server.CreateObject("ADODB.RecordSet")

	if Request.QueryString("task") = "remove" then ' remove selected record
		for c = 1 to Request.Form.Count'  Search form for records to delete
			ID = Request.Form.Item(c)
			if isNumeric(ID) and inStr(Request.Form.key(c),"box") > 0  then ' delete record
		'		rsDB.Open "DELETE FROM keywords WHERE keywordID=" & ID, keywordsConn, 3, 1
				rsDB.Open "UPDATE keywords SET activeRecord=false WHERE keywordID=" & ID, keywordsConn, 3, 1
				delCount = delCount + 1
			end if
		next
		Set rsDB = Nothing
		Response.Redirect( frameName & ".asp?msgCode=4&search=hold&delCount=" & delCount )
	end if ' task = "remove"
	
	ID = Request.QueryString("ID") ' 0 if a new record
	if ID = "" or not isNumeric(ID) then Response.Redirect(frameName & ".asp?msgCode=1&search=hold")
	
	engineID = Request.QueryString("e")
	if engineID = "" or not isNumeric(engineID) then engineID = 1 'default
	
	activeRecord = checkNull(Request.Form("activeRecord"),"t/f")
	dateAdded = checkNull(Request.Form("dateAdded"),"date")
	dateUpdated = checkNull(Request.Form("dateUpdated"),"date")
	
	keyword = checkNull(lCase(Request.Form("keyword")),50)
	targetPage = checkNull(Request.Form("targetPage"),40)
	
	keywordResults = checkNull(Request.Form("keywordResults"),"num") ' change a m into a million
	keywordRank = checkNull(Request.Form("keywordRank"),"int")
	if isNull(keywordRank) then keywordRank = 0
	
'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = ""
	
	if isNull(keywordRank) then eCode = eCode & "3" end if
	if isNull(keywordResults) then eCode = eCode & "2" end if
	
	if ID = 0 then ' duplicate keyword check for new keywords
		rsDB.Open "SELECT keywords.keyword FROM keywords WHERE keyword = '" & keyword & "'",keywordsConn,0,1
		if not rsDB.BOF and not rsDB.EOF then eCode = eCode & "4" ' matching account found
		rsDB.Close
	end if
	
	if notValid(keyword,3) then eCode = eCode & "1" end if
	
'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++
	
'	Save to the database
	if eCode = "" then ' no errors
		if ID = 0 then '  new record
			newRecord = true
			rsDB.CursorLocation = 3
			rsDB.Open "keywords", keywordsConn, 1, 3 ' create a new record
			rsDB.addNew
			rsDB("dateAdded") = date()
			rsDB("keyword") = keyword ' only save upon adding
			rsDB.Update
			ID = rsDB("keywordID")
			rsDB.Close
		end if

'		Update the record
		rsDB.Open "SELECT keywords.activeRecord, keywords.dateUpdated, keywords.targetPage FROM keywords WHERE keywordID=" & ID, keywordsConn, 1, 3
		rsDB("activeRecord") = activeRecord
		rsDB("dateUpdated") = date()
		rsDB("targetPage") = targetPage
		rsDB.Update
		rsDB.Close
		
'		Update the keywordStats record
		rsDB.Open "SELECT keywordStats.rank, keywordStats.results, keywordStats.dateUpdated FROM keywordStats WHERE engineID=" & engineID & " AND keywordID=" & ID & " AND (dateAdded>='" & formatDate(dateSerial(year(date()),month(date()),1)) & "' AND dateAdded<='" & formatDate(dateSerial(year(date()),month(date())+1,0)) & "')", keywordsConn,1,3
		if not rsDB.BOF and not rsDB.EOF then ' found existing stat
			rsDB("dateUpdated") = date()
			rsDB("results") = keywordResults
			rsDB("rank") = keywordRank
			rsDB.Update
			else ' add a new keywordStats record
				rsDB.Close
				rsDB.Open "keywordStats", keywordsConn, 1, 3 ' create a new record
				rsDB.addNew
				rsDB("dateAdded") = date()
				rsDB("dateUpdated") = date()
				rsDB("engineID") = engineID
				rsDB("keywordID") = ID
				rsDB("results") = keywordResults
				rsDB("rank") = keywordRank
				rsDB.Update
		end if
		rsDB.Close
		set rsDB = Nothing
		
	'	if Session("searchField") = "" then
	'		Session("searchField") = "serviceName"
	'	end if
	'	Session("searchText") = serviceName
		
		if Request.form("addNewKeyword") then Response.Redirect( frameName & "_edit.asp?ID=0")' go direct to add another record
		if Request.form("goToNext") then Response.Redirect( frameName & "_edit.asp?ID=" & ID+1)' go direct to edit next record
		
		if newRecord then Response.Redirect( frameName & ".asp?msgCode=3&search=hold")' new record added
		Response.Redirect( frameName & ".asp?msgCode=2&search=hold")' record updated

		else ' Form validation error -- create form to pass info back to _edit.asp page			
			Response.Write("<html><head></head><body style='margin-top:10px;' background='../images/background.gif' onLoad='document.forms[0].submit();'>" & chr(10))
			Response.Write("<div align='center' style='background: url(../images/banner_admin.gif) no-repeat center top;'><br><img src='../images/spacer.gif' width='2' height='1000'></div>" & chr(10))
	'		Response.Write("<form method='post' action='" & frameName & "_edit.asp?ID=" & ID & "&eCode=" & eCode & "' id=form1 name=form1>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?ID=" & ID & "&e=" & engineID & "&eCode=" & eCode & "' id=form1 name=form1>" & chr(10))
			Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
			Response.Write("<input type='hidden' name='activeRecord' value=""" & activeRecord & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateAdded' value=""" & dateAdded & """>" & chr(10))
			Response.Write("<input type='hidden' name='dateUpdated' value=""" & dateUpdated & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='keyword' value=""" & keyword & """>" & chr(10))
			Response.Write("<input type='hidden' name='targetPage' value=""" & targetPage & """>" & chr(10))
			
			Response.Write("<input type='hidden' name='keywordResults' value=""" & keywordResults & """>" & chr(10))
			Response.Write("<input type='hidden' name='keywordRank' value=""" & keywordRank & """>" & chr(10))

			Response.Write("<noscript><input type='submit' value='Error - return to the form' id='submit1' name='submit1'></form></body></html>" & chr(10))
			Response.flush
	end if ' eCode = 0
%>