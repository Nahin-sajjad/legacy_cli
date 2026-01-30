<%
'	ver 5.0 2/26/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_accounts.asp'-->
<!-- array-->

<%
	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")
	
	autoCreate = false ' use true for testing
	select case task
		case "auto"
			autoCreate = true
			
		case else ' verify admin or member logged in
			if not session("passAccess") then Response.Redirect("login.asp?task=logout")

	end select

'	+++++	Define page vars
	frameName = "groups_close"
	tableWidth = 600
	colSpan = 2
	emailTableWidth = 600
	emailColSpan = 2
	
'	basePageTitle = "<a href='../kb/menu_inventory.asp' class='linkHeading'>Inventories:</a>&nbsp;"
	basePageTitle = "<a href='tools.asp' class='linkHeading'>Tools:</a>&nbsp;"
	
	eCode = Request.QueryString("eCode")
	groupCode = Request.QueryString("gc")
	if groupCode = "" or not isNumeric(groupCode) then groupCode = Request.form("groupCode")
	if groupCode = "" or not isNumeric(groupCode) then groupCode = 0 ' Response.Redirect("account.asp?msgCode=8")
	groupCode = int(groupCode)
	
	pageTitle = "Close group " & groupCode
	if groupCode = 0 then pageTitle = "Close a group"
	
	infoHtml = "Using this tool will close group " & groupCode & " and perform common tasks.<br>&nbsp;<br>"
	if groupCode = 0 then infoHtml = "Use this tool to close a group and perform common tasks.<br>&nbsp;<br>"
	
	set rsDB = Server.CreateObject("ADODB.RecordSet")
	
	if groupCode > 0 then ' existing record
		if eCode = "" then ' no validation error - first time to page - set fields from db
			SQL = "SELECT info.ID, info.activeRecord, info.groupName, info.resultsAccess, info.dateCollected, info.dateClosed, infoInfo.asiUsers, infoInfo.asiCount, infoInfo.oasiUsers, infoInfo.oasiCount, infoInfo.assetUsers, infoInfo.assetCount, infoInfo.notes FROM info INNER JOIN infoInfo ON info.logID=infoInfo.logID WHERE groupCode=" & groupCode
'			Response.Write("<br>SQL=" & SQL )
			rsDB.Open SQL, logConn,1,1
			if not rsDB.bof and not rsDB.eof then
'				activeRecord = rsDB("activeRecord")
				ID = rsDB("ID")
				groupName = rsDB("groupName")
				notes = rsDB("notes")
				resultsAccess = rsDB("resultsAccess")
				dateCollected = rsDB("dateCollected")
				
				asiUsers = rsDB("asiUsers") ' expected
				oasiUsers = rsDB("oasiUsers") ' expected
				assetUsers = rsDB("assetUsers") ' expected
				doubleUsers = ""'rsDB("doubleUsers") ' expected
			
'				+++++	Counts display only - not editable - Calculated thru admin/tools_recalc.asp routine			
				asiCount = rsDB("asiCount")
				oasiCount = rsDB("oasiCount")
				doubleCount = 0
'				+++++	Convert ASI's and OASI's to use doubles
				if asiCount > 0 and oasiCount > 0 then ' create double count
					if asiCount > oasiCount then
						doubleCount = oasiCount
						asiCount = asiCount - oasiCount	
						oasiCount = 0					
						else
							if oasiCount > asiCount then
								doubleCount = asiCount
								oasiCount = oasiCount - asiCount
								asiCount = 0
								else ' asiCount = oasiCount				
									doubleCount = asiCount
									asiCount = 0
									oasiCount = 0
							end if
					end if
				end if
				
				assetCount = rsDB("assetCount")

			end if
			rsDB.Close
		end if ' if eCode = ""
'		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<font class='fontMed'><b>Editing " & pageSingle & " #" & ID & "</font></b>"
'		pageInfo = pageInfo & "<font class='fontMed'><b>, " & accountName & "</b></font>"
'		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		
		else ' groupCode = 0 : group not selected yet
'			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b>Adding a new " & pageSingle & "</b>"
			if eCode = "" then ' first time to page, set defaults for new group
				notes = ""
			end if ' if eCode = ""
	end if ' ID > 0
	
'	pageInfoSaveHtml = "&nbsp;&nbsp;&nbsp;<img src='../images/system/icon_system_save.gif' width='18' height='18'>&nbsp;<a href='javascript:send();' class='linkMed'>Save Information</a>&nbsp;"
'	pageInfoExitHtml = "<img src='../images/system/icon_system_exit.gif' width='18' height='18'>&nbsp;<a href='" & frameName & ".asp?search=hold' class='linkMed'>Exit Without Saving</a>"
	dim msgText(12)

'	onLoad = "document.editForm.firstName.focus();"
	if eCode <> "" or task = "close" then ' retrieve entered fields
		eCodeInfo = Request.Form("eCodeInfo")
'		activeRecord = Request.Form("activeRecord")
		ID = Request.Form("ID")
		groupName = Request.Form("groupName")
		notes = Request.Form("notes")
		dateCollected = Request.Form("dateCollected")
				
		sendClosedEmail = checkNull(Request.Form("sendClosedEmail"),"t/f")
		includeGraphs = checkNull(Request.Form("includeGraphs"),"t/f")
		inventoryAllowed = checkNull(Request.Form("inventoryAllowed"),"t/f")
		resultsAccess = checkNull(Request.Form("resultsAccess"),"t/f")
		emailSummary = checkNull(Request.Form("emailSummary"),"t/f")
		createInvoice = checkNull(Request.Form("createInvoice"),"t/f")
		
		asiUsers = Request.Form("asiUsers") ' expected
		oasiUsers = Request.Form("oasiUsers") ' expected
		doubleUsers = Request.Form("doubleUsers") ' expected
		assetUsers = Request.Form("assetUsers") ' expected
		
		asiCount = Request.Form("asiCount")
		oasiCount = Request.Form("oasiCount")
		doubleCount = Request.Form("doubleCount")
		assetCount = Request.Form("assetCount")

'		Validation error codes
'		dim msgText(12)
		msgText(1) = "Group " & groupCode & " has been closed <font color='#009900'>successfully</font>."
		msgText(2) = "Please enter a numeric value for the number of Individual Inventories (ASI's) for the order."
		msgText(3) = "Please enter a numeric value for the number of Organizational Inventories (OASI's) for the order."
		msgText(4) = "Please enter a numeric value for the number of Double Inventories (ASI's&OASI's) for the order."
		msgText(5) = "Please enter a numeric value for the number of Situational Evaluations (ASSET's) for the order."
'		msgText(8) = "The comments text you entered is " & eCodeInfo & " characters long.<br>Please limit it to 250 characters."
		msgText(11) = "The group request has been assigned <font color='#009900'>successfully</font>." ' follow_up_edit.asp

		msgText(8) = "The group code needed to close the group was not valid.</big><br><font color='#990000'>No actions were completed.</font><br>&nbsp;" ' group_close.asp
		msgText(9) = "The group code needed to email information was not valid.</big><br><font color='#990000'>No actions were completed.</font><br>&nbsp;" ' group_close.asp

		select case (eCode)
'			case 1
'				onLoad = "document.editForm.firstName.focus();document.editForm.firstName.select();"

		end select

	end if
	
	if eCode = "" and task <> "close" then ' first time to page, set defaults
		sendClosedEmail = true
		includeGraphs = true
		inventoryAllowed = false
		emailSummary = true
		createInvoice = true
	end if ' if eCode = ""
			
	leaderName = getGroupLeaderName("",ID) ' functions_record_display
	leaderEmail = getGroupLeaderEmail(ID) ' functions_record_display
		
	groupClosed = false	
	if task = "close" then
		if groupCode = 0 then Response.Redirect(frameName & ".asp?eCode=8")
		pageTitle = "Group " & groupCode & " has been closed"
		infoHtml = "" ' reset
		
'		++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++	Close group in log.mdb info table
		rsDB.Open "UPDATE info SET dateClosed=#" & date() & "#, dateUpdated=#" & date() & "# WHERE groupCode=" & groupCode,logConn,1,3
		taskText = "Group #" & groupCode & ", " & groupName & ", for group leader<br>" & leaderName & " has been closed <font color='#009900'>successfully</font> on " & now() & ".<br>&nbsp;<br>"
	
'		++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++	Update online inventory access
		if not inventoryAllowed then ' no access allowed
			rsDB.Open "UPDATE info SET asiAllowed=false, oasiAllowed=false, assetAllowed=false WHERE groupCode=" & groupCode,logConn,1,3			
		end if
		if inventoryAllowed then
			taskText = taskText & "Participants in this group <font color='#009900'>may log in</font> and use an inventory online.<br>"
			else
				taskText = taskText & "Participants in this group <font color='#990000'>may not log in</font> and use an inventory online.<br>"
		end if
'		Response.Write("<br>inventoryAllowed=" & inventoryAllowed)
		
'		++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++	Update online results Access
		rsDB.Open "UPDATE info SET resultsAccess=" & resultsAccess & " WHERE groupCode=" & groupCode,logConn,1,3
		if resultsAccess then
			taskText = taskText & "Participants in this group <font color='#009900'>may view</font> the results from their inventory online.<br>"
			else
				taskText = taskText & "Participants in this group <font color='#990000'>may not view</font> the results from their inventory online.<br>"
		end if
		taskText = taskText & "&nbsp;<br>"
		
'		Response.Write("<br>resultsAccess=" & resultsAccess)
'		Response.Flush
		
'		++++++++++++++++++++++++++++++++++++++++++++++++++++++++	
		if createInvoice then
'			Find default account Terms and orderType setting
			rsDB.Open "SELECT accountInfo.termsID, groupInfo.groupTypeID FROM accountInfo LEFT JOIN groupInfo ON accountInfo.ID=groupInfo.ID WHERE accountInfo.ID=" & ID, recordsConn,1,1
			if not rsDB.bof and not rsDB.eof then
				termsID = rsDB("termsID")
				groupTypeID = rsDB("groupTypeID")
			end if
			rsDB.close
			if not isNumeric(termsID) or termsID = "" then termsID = null
			if not isNumeric(groupTypeID) or groupTypeID = "" then groupTypeID = 1 ' For-Profit (Consultants, etc)
		
'			++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'			+++++	dim prices(5,x) array for pricing schedule set in ssi/functions_accounts
'			+++++	prices() needed by inventoryToCart() function
'			+++++	Add ASI,OASI,Double,ASSET and starter kit items to cart system
			allDigitalOrder = inventoryToCart(groupTypeID,asiCount,oasiCount,doubleCount,assetCount,false) ' functions_accounts

			shipMethodID = 2 ' UPS ground ' checkNull(shipMethodID,"num")
			if allDigitalOrder then shipMethodID = 12 ' digital ' checkNull(shipMethodID,"num")
			
	'		+++++	Create estimated cost
			totalOrder = 0
			totalInstruments = (prices(1,groupTypeID)*asiCount) + (prices(2,groupTypeID)*oasiCount) + (prices(3,groupTypeID)*assetCount) + (prices(4,groupTypeID)*doubleCount)
			totalOrder = totalOrder + totalInstruments
			extraCost = 0
	'		if starterKit then extraCost = extraCost + prices(5,groupTypeID)
			totalOrder = totalOrder + extraCost
			
'			++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'			+++++	Add a new record to the orders DB and save info
			rsDB.Open "orders", recordsConn ,1 ,3 ' to orders table
			rsDB.Addnew ' vars set by ssi/cart_invoice

			rsDB("ID") = ID ' account.ID
			rsDB("orderType") = checkNull(groupTypeID,"int")
			rsDB("groupCode") = checkNull(groupCode,"num")
			rsDB("allDigitalOrder") = allDigitalOrder
			
			rsDB("dateAdded") = Date()
			rsDB("timeAdded") = Time()
			rsDB("dateUpdated") = Date()
	
			rsDB("shipMethodID") = checkNull(shipMethodID,"num")
			rsDB("shipWeight") = 0 'checkNull(shipWeight,"longInt")' grams
			
			rsDB("invoiceTotal") = checkNull(totalOrder,"num")
			rsDB("subTotal") = checkNull(totalOrder,"num")
			rsDB("itemsWholesaleTotal") = 0 'checkNull(itemsWholesaleTotal,"num")
			rsDB("shipCostTotal") = 0 'checkNull(shipCostTotal,"num") ' created by ../ssi/cart_invoice.asp
			rsDB("salesTax") = 0 ' checkNull(salesTax,"num")
	
			rsDB("orderMethodID") = 1 ' website
			rsDB("payMethodID") = 1 ' check
			rsDB("termsID") = checkNull(termsID,"int") ' add terms from account setting to order
	
			rsDB.Update
			orderID = rsDB("orderID") ' get new order number (Will be invoice #)
			rsDB.Close
	
'			comments stored in their own table
			comments = groupName & " group #" & groupCode & "."
			comments = comments & chr(13) & "Group " & groupCode & " was opened on " & dateCollected & " and closed on " & date() & "."
			call saveComments(orderID,comments) ' ssi/functions_formatting
	
'			++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'			+++++	Add order details to DB
			for counter = 1 to session("cartItem")
	'			+++++	Remove items from stock
	'			if application("stockSystem") <> "noTrack" then
	'				itemStock = rsDB("itemStock") - session("itemQ" & counter )
	'				rsDB("itemStock") = itemStock
	'			end if

	'			+++++	Increase qtySold tracking count
	'			qtySold = rsDB("qtySold") + checkNull(session("itemQ" & counter ),"int")
	'			rsDB("qtySold") = qtySold

				rsDB.Open "orderDetails", recordsConn, 1, 3 ' save to orderDetails table
				rsDB.AddNew
				rsDB("orderID") = orderID
				rsDB("itemID") = checkNull(session("itemID" & counter ),"int")
				rsDB("itemName") = checkNull(session("itemName" & counter),50)
				rsDB("itemQuantity") = checkNull(session("itemQ" & counter ),"int")
				rsDB("itemPrice") = checkNull(session("itemPrice" & counter ),"num")
				rsDB("itemWholesaleCost") = 0 ' checkNull(itemWholesaleCost,"num")
				rsDB("shipCost") = 0 ' checkNull(shipCost,"num")
				rsDB("itemWeight") = 0 ' checkNull(itemWeight,"longInt")' grams
				rsDB.Update
				rsDB.Close
			next
			
			set rsDB = Nothing
	
'			session("orderSaved") = true ' set to not allow duplicate orders.  Cart_order_confirm.asp resets
	
			if session("cartItem") > 0 then ' track order
			'	++++++++++++++++++++++++++++++++++++++++++++++++++++
			'	++++++++  stats web counter component    +++++++++++
			'	++++++++ order counter +++++++++++
			'	+++++++ stats tracker ver 3.0 : 7/15/2005

			'	statsPath = Server.MapPath("/_private/stats.mdb")
			'	statsConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & statsPath & ";"
					
				Set rsDB = Server.CreateObject("ADODB.Recordset")
				Set rsDB2 = Server.CreateObject("ADODB.Recordset")
								
			'	+++++++++++ Save stats request info to stats.mdb  +++++++++++++
				SQL = "SELECT stats.* FROM stats WHERE ID=1"
				rsDB.Open SQL,statsConn,1,3' statsConn in ssi/dbconn.asp
				if not rsDB.BOF and not rsDB.EOF then
					currentDate = rsDB("currentDate")
					
					rsDB("totalRecord1") = rsDB("totalRecord1") + 1
			'		Update proform count also
			'		if session("proForm") then rsDB("totalRecord2") = rsDB("totalRecord2") + 1
								
					rsDB.Update
									
					SQL = "SELECT monthlyData.record1,monthlyData.record2 FROM monthlyData WHERE statDate=#" & month(currentDate) & "/1/" & year(currentDate) & "#"
					rsDB2.Open SQL,statsConn,1,3
					if not rsDB2.BOF and not rsDB2.EOF then
						record1 = rsDB2("record1")
						if not isNumeric(record1) then record1 = 0
						rsDB2("record1") = record1 + 1

			'			Update proform count also
			'			if session("proForm") then 
			'				record2 = rsDB2("record2")
			'				if not isNumeric(record2) then record2 = 0
			'				rsDB2("record2") = record2 + 1
			'			end if
									
						rsDB2.Update
					end if
					rsDB2.Close
					Set rsDB2 = Nothing
				end if
				rsDB.Close
				Set rsDB = nothing
						
			'	++++++++ end stats web counter component +++++++++++
			'	++++++++++++++++++++++++++++++++++++++++++++++++++++
			end if ' track
	
			taskText = taskText & "Order #" & orderID & " has been created <font color='#009900'>successfully</font> and will be emailed separately.<br>&nbsp;<br>"
		end if ' createInvoice

'		+++++	Send a group summary report?
'		Add a link on the confirmation page
'		if emailSummary then Response.Redirect("../" & application("cartFolder") & "/reports_group_summary.asp?task=closeGroup&gc=" & groupCode )
'		if emailSummary then taskText = taskText & "A group " & groupCode & " summary report has been emailed to " & leaderName & " at " & leaderEmail & " <font color='#009900'>successfully</font><br>&nbsp;<br>"
'		taskText = taskText & "<a href='../" & application("cartFolder") & "/reports_group_summary.asp?gc=" & groupCode & "' class='linkMed'>Click here to review then email the group " & groupCode & " summary report</a>"


'		+++++	Create email body for group leader notification email
		autoEmailSubject = Application("companyInitials") & " Group #" & groupCode & " has been closed"
		
		autoEmailTitleHtml =					  "<tr class='fontMed'>" & chr(10)
		autoEmailTitleHtml = autoEmailTitleHtml & "  <td colspan='" & emailColSpan & "'><b>" & autoEmailSubject & "</b><br>&nbsp;</td>" & chr(10)
		autoEmailTitleHtml = autoEmailTitleHtml & "</tr>" & chr(10)
'		autoEmailTitleHtml = autoEmailTitleHtml & getBlockDivHtml(emailTableWidth,emailColSpan)

		userConfirmText = taskText' & "<br>"

'		+++++	Look for appropriate graphs
'		Under development
	'	if includeGraphs then
	'		userConfirmText = userConfirmText & "Graphs available for this group:<br>"
	'		userConfirmText = userConfirmText & "&nbsp;<br>"
	'	end if
		
		userConfirmText = userConfirmText & "Helpful links:<br>"
		userConfirmText = userConfirmText & "<a href='http://assess.connectiveleadership.com/" & application("cartFolder") & "/account_login.asp?task=login' class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_intranet.gif' width='18' height='18' border='0'>&nbsp;<b>Log into the ASI Research Center</b></a><br>"
		userConfirmText = userConfirmText & "<a href='http://assess.connectiveleadership.com/" & application("cartFolder") & "/reports_group_summary.asp?gc=" & groupCode & "' class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_reports_group.gif' width='18' height='18' border='0'>&nbsp;<b>View the group " & groupCode & " summary report</b></a>&nbsp;<font class='fontSmall'>(Must be logged in to the ASI Research Center first)</font><br>"
		userConfirmText = userConfirmText & "<a href='http://assess.connectiveleadership.com/" & application("cartFolder") & "/group_menu.asp?gc=" & groupCode & "' class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_graphs.gif' width='18' height='18' border='0'>&nbsp;<b>View graphs available for group " & groupCode & "</b></a>&nbsp;<font class='fontSmall'>(Must be logged in to the ASI Research Center first)</font><br>"
		userConfirmText = userConfirmText & "&nbsp;<br>"

		userConfirmText = userConfirmText & "If you have any questions, please feel free to contact the Institute.<br>"
		userConfirmText = userConfirmText & "&nbsp;<br><table class='fontMed' border='0' cellspacing='0' cellpadding='0'>" & getAddressBlock() & "</table>"					
'		Response.Write ( userConfirmText )
		
		userConfirmTextHtml =						"<tr class='fontMed'>" & chr(10)
		userConfirmTextHtml = userConfirmTextHtml & "  <td colspan='" & emailColSpan & "'>" & userConfirmText & "</td>" & chr(10)
		userConfirmTextHtml = userConfirmTextHtml & "</tr>" & chr(10)
'		userConfirmTextHtml = userConfirmTextHtml & getBlockDivHtml(emailTableWidth,emailColSpan)
		
		if sendClosedEmail then
'			+++++	Assemble page to email'
			autoEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & autoEmailTitleHtml & userConfirmTextHtml & getBlockHtmlCloseTable() & getBlockHtmlFooter()
			emailLeaderOk = false
			emailAsiOk = false
		
'			+++++	Send group leader email
			if sendEmail(leaderEmail,Application("mainEmail"),autoEmailSubject,autoEmailMessage,0) then emailLeaderOk = true ' ssi/functions_formatting

'			+++++	Send ASI a copy
			if sendEmail(application("mainEmail"),makeValidEmail(leaderEmail),autoEmailSubject,autoEmailMessage,0) then emailAsiOk = true' ssi/functions_formatting

'			+++++	Send a copy to the site admin
'			call sendEmail(application("adminEmail"),makeValidEmail(leaderEmail),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
		
		end if ' sendClosedEmail
		
		groupClosed = true
		
	end if ' task = "close" 

	pageIconHtml = "<img src='../images/system/icon_system_close_group.gif' width='18' height='18' border='0'>"

%>

<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<script language="javascript">
<!--
	function send() {
		if (validate()) { 
			document.editForm.task.value='close';
			document.editForm.submit();
			}  // Submit form
	    return;
		}// send

	function validate() {
		form = document.editForm;
		
		// groupCode
		var gc = form.groupCode;
		if ( gc.options[gc.selectedIndex].value == '' ) {
			alert("Please select a group to close from the drop down menu");
			gc.focus();
			return (false);
			}
			
		return true;
		}// validate

//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 14px; height: 19px; width: <%=tableWidth-20%>px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatSmall { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 30px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<form method="post" action="<%=frameName%>.asp" name="editForm" id="editForm">
<input type="hidden" name="task" value="search">
<input type="hidden" name="ID" value="<%=ID%>">
<input type="hidden" name="groupName" value="<%=groupName%>">
<input type="hidden" name="notes" value="<%=notes%>">
<input type="hidden" name="dateCollected" value="<%=dateCollected%>">

<!--#include virtual='/ssi/banner_admin.asp'-->

<div align="center"><center>
<table class="tableStyle1a" width="<%=tableWidth%>" cellpadding="0" cellspacing="0">
  <tr class="heading1">
	<td><img src='../images/spacer.gif' width="<%=tableWidth-250%>" height="1"></td>
	<td><img src='../images/spacer.gif' width="250" height="1"></td>
  </tr>
  <tr class="heading1">
    <td align="left" height='26'><%=basePageTitle%><%=pageTitle%></td>
    <td align="right"><%=pageIconHtml%></td>
  </tr>
</table>
</center></div>

<div align='center'><center>
<table class='tableStyle2a' width='<%=tableWidth%>' border='0' cellpadding='0' cellspacing='0'>
  <tr class="heading2">
	<td><img src='../images/spacer.gif' width="20" height="1"></td>
	<td><img src='../images/spacer.gif' width="<%=tableWidth-20%>" height="1"></td>
  </tr>
<%
	call displayValidationMsg(eCode,true) ' functions_extras.asp
	
'		Display infoHtml	
		Response.Write("<tr><td colspan='" & colSpan & "'>" & infoHtml & "</td></tr>" & chr(10))
	
		if groupCode > 0 then ' group already selected, show info
%>
		  <tr>
			<td colspan='<%=colSpan%>'><b>Group information:</b>
			<br><a href='groups_display.asp?groupCode=<%=groupCode%>' class='linkMed'>Group #<%=groupCode%></a>
			<br>Group leader: <a href='leaders_edit.asp?ID=<%=ID%>' class='linkMed'><%=leaderName%></a>
			<br>Leaders email: <a href='mailto:<%=leaderEmail%>?subject=<%=application("companyInitials")%>:' class='linkMed'><%=leaderEmail%></a></td>
		  </tr>
<%			
			if not isNull(notes) and not groupClosed then
%>
				<tr>
				  <td colspan='<%=colSpan%>'>&nbsp;<br><b>Group <%=groupCode%> notes: </b><%=notes%></td>
				</tr>
<%
			end if
		end if
		
	if not groupClosed then ' display close a group options
%>
		<tr>
		  <td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
		</tr>
		<tr>
		  <td valign='top'><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
		  <td colspan='<%=colSpan-1%>'>Select the group you wish to close:</td>
		</tr>
		<tr>
		  <td></td>
		  <td colspan='<%=colSpan-1%>'>
<%
		SQL = "SELECT info.ID, info.activeRecord, info.groupCode, info.groupName, info.dateClosed FROM info WHERE dateClosed IS NULL ORDER BY groupCode ASC"
'		Response.Write("<br>SQL=" & SQL )
		rsDB.Open SQL, logConn,1,1
		if not rsDB.bof and not rsDB.eof then
			Response.Write("<select name='groupCode' class='editFormSelectFieldFormat' onChange=""document.editForm.task.value='search';document.editForm.submit()"">" & chr(10))
			Response.Write("<option value='0'>- Select one of these open groups in the drop down menu to close</option>" & chr(10))
					
			while not rsDB.EOF ' display records
				groupCodeHtml = rsDB("groupCode")
				extraInfo = ""
				if not(rsDB("activeRecord")) then extraInfo = "(In-active) "
				if not(rsDB("dateClosed")) then extraInfo = extraInfo & "(Closed)"
				subLeaderName = getGroupLeaderName("",rsDB("ID")) ' functions_record_display
	
				Response.Write("  <option value='" & rsDB("groupCode") & "'")
				if cStr(groupCode) = cStr(rsDB("groupCode")) then Response.Write(" selected")
				Response.Write(">" & groupCodeHtml & " | " & subLeaderName & " | " & rsDB("groupName") & extraInfo & "</option>" & chr(10))	

				rsDB.MoveNext
			wend
			Response.Write("</select>" & chr(10))
			else ' no groups found
				Response.Write("<img src='../images/system/icon_ex.gif' width='18' height='18'>No groups are available" & chr(10))			
		end if
		rsDB.close
%>
		  </td>
		</tr>
<%
		if groupCode > 0 then ' display form options
%>
		  <tr>
			<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
		  </tr>
		  <tr>
			<td valign='top'><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
			<td colspan='<%=colSpan-1%>'><input type='checkbox' value='true' name='sendClosedEmail'<%if sendClosedEmail then Response.Write(" checked")%>>&nbsp;Yes, email a 'This group has closed' email to <%=leaderName%></td>
		  </tr>
		  <tr>
			<td valign='top'></td>
			<td colspan='<%=colSpan-1%>'><input type='checkbox' value='true' name='includeGraphs'<%if includeGraphs then Response.Write(" checked")%>>&nbsp;Yes, include information and links on graphs available for group <%=groupCode%> in the email</td>
		  </tr>
		  <tr>
			<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
		  </tr>
		  <tr>
			<td valign='top'><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
			<td colspan='<%=colSpan-1%>'><input type='checkbox' value='true' name='inventoryAllowed'<%if inventoryAllowed then Response.Write(" checked")%>>&nbsp;Yes, continue to allow online inventory access for group <%=groupCode%> participants</td>
		  </tr>
		  <tr>
			<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
		  </tr>
		  <tr>
			<td valign='top'><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
			<td colspan='<%=colSpan-1%>'><input type='checkbox' value='true' name='resultsAccess'<%if resultsAccess then Response.Write(" checked")%>>&nbsp;Yes, allow access for group <%=groupCode%> participants to view their results</td>
		  </tr>
		  <tr>
			<td valign='top'></td>
			<td colspan='<%=colSpan-1%>'><font class='fontSmall'>(The current setting has been loaded.  Some groups will need to end results access.)</td>
		  </tr>
		  <tr>
			<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
		  </tr>
		  <tr>
			<td valign='top'><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
			<td colspan='<%=colSpan-1%>'>A link to review the group <%=groupCode%> summary report will be displayed when the group is closed.</td>
		  </tr><!--
		  <tr>
			<td valign='top'><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
			<td colspan='<%=colSpan-1%>'><a href='javascript:openPopupWindow("../<%=application("cartFolder")%>/reports_group_summary.asp?gc=<%=groupCode%>",600,700);' class='linkMed'>Click here to review then email the group <%=groupCode%> summary report</td>
		  </tr>
		  <tr>
			<td valign='top'><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
			<td colspan='<%=colSpan-1%>'><input type='checkbox' value='true' name='emailSummary'<%if emailSummary then Response.Write(" checked")%>>&nbsp;Yes, email the group <%=groupCode%> summary report to <%=leaderName%></td>
		  </tr>-->
		  <tr>
			<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
		  </tr>
		  <tr>
			<td valign='top'><img src='../images/nav_dot_td.gif' width="10" height="18"></td>
			<td colspan='<%=colSpan-1%>'><input type='checkbox' value='true' name='createInvoice'<%if createInvoice then Response.Write(" checked")%>>&nbsp;Yes, create an invoice</td>
		  </tr>
		  <tr>
			<td valign='top'></td>
			<td colspan='<%=colSpan-1%>'>Expected: ASI's:&nbsp;<%=asiUsers%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;OASI's:&nbsp;<%=oasiUsers%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;ASSET's:&nbsp;<%=assetUsers%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Total:&nbsp;<%=asiUsers+oasiUsers+assetUsers%></td>
		  </tr>
		  <tr>
			<td valign='top'></td>
			<td colspan='<%=colSpan-1%>'>Actual:&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;ASI's:&nbsp;<input class="editFormTextFormatSmall" type="text" size="4" name="asiCount" value="<%=asiCount%>" maxlength="6">&nbsp;&nbsp;&nbsp;&nbsp;OASI's:&nbsp;<input class="editFormTextFormatSmall" type="text" size="4" name="oasiCount" value="<%=oasiCount%>" maxlength="6">&nbsp;&nbsp;&nbsp;&nbsp;Doubles:&nbsp;<input class="editFormTextFormatSmall" type="text" size="4" name="doubleCount" value="<%=doubleCount%>" maxlength="6">&nbsp;&nbsp;&nbsp;&nbsp;ASSET's:&nbsp;<input class="editFormTextFormatSmall" type="text" size="4" name="assetCount" value="<%=assetCount%>" maxlength="6">&nbsp;&nbsp;&nbsp;&nbsp;Total:&nbsp;<%=asiCount+oasiCount+(2*doubleCount)+assetCount%></td>
		  </tr>
		  <tr>
			<td valign='top'></td>
			<td colspan='<%=colSpan-1%>'><font class='fontSmall'>(An invoice will be created but not emailed.  Please review the invoice then email it to the client.)</td>
		  </tr>
		  <tr>
			<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='20'></td>
		  </tr>
		  <tr>
			<td valign='top'><img src='../images/system/icon_system_close_group.gif' width="18" height="18"></td>
			<td colspan='<%=colSpan-1%>'><a href='javascript:send();' class='linkMed'>Click here to close this group and perform the selected tasks</a></td>
		  </tr>
<%
		end if
	
		else ' groupClosed = true
%>
		  <tr>
			<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='20'></td>
		  </tr>
		  <tr>
			<td colspan='<%=colSpan%>'><%=taskText%><img src='../images/system/icon_system_reports_group.gif' width='18' height='18' border='0'>&nbsp;<%="<a href='../" & application("cartFolder") & "/reports_group_summary.asp?gc=" & groupCode & "' class='linkMed'>Click here to review then email the group " & groupCode & " summary report</a>"%></td>
		  </tr>
		  <tr>
			<td colspan='<%=colSpan%>'><%if emailLeaderOk then Response.Write("&nbsp;<br><img src='../images/system/icon_check.gif' width='18' height='18' border='0'>&nbsp;<b>An email has been sent to " & leaderEmail & " <font color='#009900'>successfully</font>:</b><br>&nbsp;<br>" & userConfirmText)%></td>
		  </tr>
<%
	end if ' not groupClosed
%>
  <tr>
	<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='10'></td>
  </tr>
  
  </form>
  
</table>
</center></div>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
