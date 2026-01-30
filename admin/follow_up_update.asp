<%
'	4/30/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

'	Component version 2.0 5/10/2006

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'	+++++	Define page vars
	baseFrameName = "leads"
	frameName = "follow_up"

	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	ID = Request.QueryString("ID")
	if ID = "" then Response.Redirect( baseFrameName & ".asp?msgCode=1&search=hold")
	if ID = "0" then Response.Redirect( baseFrameName & ".asp?msgCode=5&search=hold") ' no new record allowed
	
	lastName = checkNull(Request.Form("lastName"),30) ' pass in for session searchText
	
	reviewDate = checkNull(Request.Form("reviewDate"),"date")
	reviewAdminID = checkNull(Request.Form("reviewAdminID"),"int")
	contactedDate1 = checkNull(Request.Form("contactedDate1"),"date")
	contactedByAdminID1 = checkNull(Request.Form("contactedByAdminID1"),"int")
	contactedMethod1 = checkNull(Request.Form("contactedMethod1"),"int")
	contactedDate2 = checkNull(Request.Form("contactedDate2"),"date")
	contactedByAdminID2 = checkNull(Request.Form("contactedByAdminID2"),"int")
	contactedMethod2 = checkNull(Request.Form("contactedMethod2"),"int")
	leadReview = checkNull(Request.Form("leadReview"),"memo")
	
'	++++++++++++++++++++  start form validaton  +++++++++++++++++++++++++++
	eCode = "" ' multiple message system

	if len(leadReview) > 250 then
		eCode = eCode & "8" ' text too long
		eCodeInfo = len(leadReview)
	end if
	
'	++++++++++++++++++++  end validaton  ++++++++++++++++++++++++++++++++++

'	Set ReviewDate if needed
	if isNull(reviewDate) then ' if a contacted date is entered set the reviewed date
		if not isNull(contactedDate1) then reviewDate = date()
		if not isNull(contactedDate1) then reviewAdminID = contactedByAdminID1
		if not isNull(contactedDate2) then reviewDate = date()
		if not isNull(contactedDate2) then reviewAdminID = contactedByAdminID2
	end if

'	Save info to the database
	if eCode = "" then ' no errors
'		Check to see if a leadInfo record exists for this account		
		rsDB.Open "SELECT leadInfo.ID FROM records.leadInfo WHERE ID=" & ID, recordsConn,1,3
		if rsDB.BOF and rsDB.EOF then ' no record - create a new one
			rsDB.close
			rsDB.Open "records.leadInfo", recordsConn, 1, 3
			rsDB.addNew
			rsDB("ID") = ID
			rsDB.Update
		end if
		rsDB.Close
		
'		Update the record 
		rsDB.Open "SELECT leadInfo.* FROM records.leadInfo WHERE ID = " & ID, recordsConn, 1, 3		
		
		rsDB("reviewDate") = reviewDate
		rsDB("reviewAdminID") = reviewAdminID
		rsDB("contactedDate1") = contactedDate1
		rsDB("contactedByAdminID1") = contactedByAdminID1
		rsDB("contactedMethod1") = contactedMethod1
		rsDB("contactedDate2") = contactedDate2
		rsDB("contactedByAdminID2") = contactedByAdminID2
		rsDB("contactedMethod2") = contactedMethod2
		
		rsDB.Update
		rsDB.Close
		
'		leadReview stored in their own table
		if isNull(leadReview) then
			rsDB.Open "DELETE FROM records.leadReviewOnly WHERE ID=" & ID, recordsConn, 1, 3
			else
				rsDB.Open "SELECT leadReviewOnly.ID FROM records.leadReviewOnly WHERE ID=" & ID, recordsConn, 1, 3
				if rsDB.BOF and rsDB.EOF then ' no record yet
					rsDB.close
					rsDB.Open "leadReviewOnly", recordsConn, 1, 3
					rsDB.addNew
					rsDB("ID") = ID
					rsDB.Update
				end if
				rsDB.close
				rsDB.Open "UPDATE records.leadReviewOnly SET leadReview=""" & leadReview & """ WHERE ID=" & ID, recordsConn, 1, 3
		end if
		
		set rsDB = Nothing
		
		if Session("searchField") = "" or isNull(Session("searchField")) then
			Session("searchField") = "fullName"
			Session("searchText") = lastName
		end if

		Response.Redirect( baseFrameName & ".asp?msgCode=2&search=hold")' record updated

		else ' form validation error -- create form to pass info back to _edit.asp page
			Response.Write("<html><head></head><body onLoad='document.forms[0].submit();'>" & chr(10))
			Response.Write("<div align='center'><center><table border='0' cellpadding='0' width='600' height='800'><tr><td align='center' valign='top' width='600' height='800'><a href='../index.asp' name='pageTop'><img src='../images/banner_admin.gif' border='0'></a><br>&nbsp;</td></tr></table></center></div><p>" & chr(10))
			Response.Write("<form method='post' action='" & frameName & "_edit.asp?ID=" & ID & "&eCode=" & eCode & "' id=form1 name=form1>" & chr(10))
			Response.Write("<input type='hidden' name='eCodeInfo' value=""" & eCodeInfo & """>" & chr(10))
		
			Response.Write("<input type='hidden' name='reviewDate' value=""" & reviewDate & """>" & chr(10))
			Response.Write("<input type='hidden' name='reviewAdminID' value=""" & reviewAdminID & """>" & chr(10))
			Response.Write("<input type='hidden' name='contactedDate1' value=""" & contactedDate1 & """>" & chr(10))
			Response.Write("<input type='hidden' name='contactedByAdminID1' value=""" & contactedByAdminID1 & """>" & chr(10))
			Response.Write("<input type='hidden' name='contactedMethod1' value=""" & contactedMethod1 & """>" & chr(10))
			Response.Write("<input type='hidden' name='contactedDate2' value=""" & contactedDate2 & """>" & chr(10))
			Response.Write("<input type='hidden' name='contactedByAdminID2' value=""" & contactedByAdminID2 & """>" & chr(10))
			Response.Write("<input type='hidden' name='contactedMethod2' value=""" & contactedMethod2 & """>" & chr(10))
			Response.Write("<input type='hidden' name='leadReview' value=""" & leadReview & """>" & chr(10))
			
			Response.Write("<noscript><input type='submit' value='Error - return to the form' id='submit1' name='submit1'></noscript>" & chr(10))
			Response.Write("</form></body></html>" & chr(10))
			Response.flush
	end if ' eCode = 0
%>