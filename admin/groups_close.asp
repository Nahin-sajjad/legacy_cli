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

	<!--#include virtual='/ssi/userInvArchive.asp'-->

	<!-- array-->

<%
	dim aUsers, oUsers, aaUsers, aoUsers, tUsers
	dim eCount, aeCount, tEval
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
	colSpan = 4
	emailTableWidth = 600
	emailColSpan = colSpan
	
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
			SQL = "SELECT info.ID, info.activeRecord, info.groupName, info.groupTypeID, info.resultsAccess, info.dateCollected, info.dateClosed, infoInfo.asiUsers, infoInfo.asiCount, infoInfo.oasiUsers, infoInfo.oasiCount,infoInfo.aspAsiUsers, infoInfo.aspAsiCount, infoInfo.aspOasiUsers, infoInfo.aspOasiCount, infoInfo.assetUsers, infoInfo.assetCount, infoInfo.assetTaskCount, infoInfo.assetposCount, infoInfo.asi360Users, infoInfo.aspAsi360Users, infoInfo.notes FROM log.info INNER JOIN log.infoInfo ON info.logID=infoInfo.logID WHERE groupCode=" & groupCode
'			Response.Write("<br>SQL=" & SQL )
			rsDB.Open SQL, logConn,1,1
			if not rsDB.bof and not rsDB.eof then
'				activeRecord = rsDB("activeRecord")
				ID = rsDB("ID")
				groupName = rsDB("groupName")
				accountNotes = rsDB("notes")
				resultsAccess = rsDB("resultsAccess")
				dateCollected = rsDB("dateCollected")
				
				asi360Users = rsDB("asi360Users")
				aspAsi360Users = rsDB("aspAsi360Users")

				groupTypeID = rsDB("groupTypeID")
				if groupTypeID <> 2 then
					if asi360Users > 0 then groupTypeID = 2 'activeRecord false or true
				end if
				if groupTypeID <> 2 then
					if aspAsi360Users > 0 then groupTypeID = 2 'activeRecord false or true
				end if
				
				asiUsers = rsDB("asiUsers") ' expected
				if not isNumeric(asiUsers) or asiUsers = "" then asiUsers = 0
				oasiUsers = rsDB("oasiUsers") ' expected
				if not isNumeric(oasiUsers) or oasiUsers = "" then oasiUsers = 0
				aspAsiUsers = rsDB("aspAsiUsers") ' expected
				if not isNumeric(aspAsiUsers) or aspAsiUsers = "" then aspAsiUsers = 0
				aspOasiUsers = rsDB("aspOasiUsers") ' expected
				if not isNumeric(aspOasiUsers) or aspOasiUsers = "" then aspOasiUsers = 0
				assetUsers = rsDB("assetUsers") ' expected
				if not isNumeric(assetUsers) or assetUsers = "" then assetUsers = 0
				doubleUsers = 0
				tripleUsers = 0
			
'				+++++	Counts display only - not editable - Calculated thru admin/tools_recalc.asp routine			
				asiCount = rsDB("asiCount")
				oasiCount = rsDB("oasiCount")
				aspAsiCount = rsDB("aspAsiCount")
				aspOasiCount = rsDB("aspOasiCount")
				tripleCount = 0
				doubleCount = 0
'				+++++	Convert ASI's and OASI's to use doubles
'				if asiCount > 0 and oasiCount > 0 then ' create double count
'					if asiCount > oasiCount then
'						doubleCount = oasiCount
'						asiCount = asiCount - oasiCount	
'						oasiCount = 0					
'						else
'							if oasiCount > asiCount then
'								doubleCount = asiCount
'								oasiCount = oasiCount - asiCount
'								asiCount = 0
'								else ' asiCount = oasiCount				
'									doubleCount = asiCount
'									asiCount = 0
'									oasiCount = 0
'							end if
'					end if
'				end if
				countUsers = asiCount + oasiCount + aspAsiCount + aspOasiCount
'jwdt				if countUsers > 2 then 'triples
'jwdt					tripleCount = countUsers\3
'jwdt					countUsers = countUsers Mod 3
'jwdt				end if
'jwdt				if countUsers > 1 then 'doubles
'jwdt					doubleUsers = 1
'jwdt					countUsers = countUsers - 2
'jwdt				end if
				aUsers=asiCount: oUsers=oasiCount: aaUsers=aspAsiCount: aoUsers=aspOasiCount: tUsers=(tripleCount*3)+(doubleCount*2)
				if tUsers > 0 then
					if aUsers > tUsers then
						aUsers = aUsers - tUsers
						tUsers=0
					else
						tUsers = tUsers - aUsers
						aUsers = 0
					end if
					if oUsers > tUsers then
						oUsers = oUsers - tUsers
						tUsers=0
					else
						tUsers = tUsers - oUsers
						oUsers = 0
					end if
					if aaUsers > tUsers then
						aaUsers = aaUsers - tUsers
						tUsers=0
					else
						tUsers = tUsers - aaUsers
						aaUsers = 0
					end if
					if aoUsers > tUsers then
						aoUsers = aoUsers - tUsers
						tUsers=0
					else
						tUsers = tUsers - aoUsers
						aoUsers = 0
					end if
				end if
				
				assetCount = rsDB("assetCount")
				assetTaskCount = rsDB("assetTaskCount")
				assetPosCount = rsDB("assetPosCount")
				if assetCount = null then assetCount=0
				if isNull(assetCount) then assetCount=0
				if assetCount="" then assetCount=0
				if assetTaskCount = null then assetTaskCount=0
				if isNull(assetTaskCount) then assetTaskCount=0
				if assetTaskCount="" then assetTaskCount=0
				if assetPosCount = null then assetPosCount=0
				if isNull(assetPosCount) then assetPosCount=0
				if assetPosCount="" then assetPosCount=0

			end if
			rsDB.Close
			
'			+++++	Get 360 focal group record count info
			evaluatorCount = getEvaluatorCount(groupCode,0) ' functions_extras
'			-1 = not a 360 group, 0 = valid 360 feedback group; no
			if not isNumeric(evaluatorCount) or evaluatorCount < 0 then evaluatorCount = 0
			aspEvalCount = getAspEvaluatorCount(groupCode,0) ' functions_extras
'			-1 = not a 360 group, 0 = valid 360 feedback group; no
			if not isNumeric(aspEvalCount) or aspEvalCount < 0 then aspEvalCount = 0

			double360Count = 0
			eCount=evaluatorCount: aeCount=aspEvalCount
			countEval = eCount + aeCount
'jwdt			if countEval >= 2 then 'doubles
'jwdt				double360Count = double360Count\2
'jwdt				countEval = countEval Mod 2
'jwdt			end if
			tEval=double360Count*2
			if tEval > 0 then
				if eCount > tEval then
					eCount = eCount - tEval
					tEval=0
				else
					tEval = tEval - eCount
					eCount = 0
				end if
				if aeCount > tEval then
					aeCount = aeCount - tEval
					tEval=0
				else
					tEval = tEval - aeCount
					aeCount = 0
				end if
			end if
			
		end if ' if eCode = ""
'		pageInfo = "<img src='../images/system/icon_system_" & frameName & "_edit.gif' width='18' height='18'>&nbsp;<font class='fontMed'><b>Editing " & pageSingle & " #" & ID & "</font></b>"
'		pageInfo = pageInfo & "<font class='fontMed'><b>, " & accountName & "</b></font>"
'		pageInfoDeleteHtml = "<img src='../images/system/icon_system_" & frameName & "_delete.gif' width='18' height='18'>&nbsp;<a href='javascript:deleteRecord();' class='linkMed'>Delete this " & pageSingle & "</a>&nbsp;&nbsp;&nbsp;"
		
		else ' groupCode = 0 : group not selected yet
'			pageInfo = "<img src='../images/system/icon_system_" & frameName & "_new.gif' width='18' height='18'>&nbsp;<b>Adding a new " & pageSingle & "</b>"
			if eCode = "" then ' first time to page, set defaults for new group
				accountNotes = ""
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
		accountNotes = Request.Form("accountNotes")
		dateCollected = Request.Form("dateCollected")
				
		sendClosedEmail = checkNull(Request.Form("sendClosedEmail"),"t/f")
		includeGraphs = checkNull(Request.Form("includeGraphs"),"t/f")
		inventoryAllowed = checkNull(Request.Form("inventoryAllowed"),"t/f")
		resultsAccess = checkNull(Request.Form("resultsAccess"),"t/f")
		emailSummary = checkNull(Request.Form("emailSummary"),"t/f")
		createInvoice = checkNull(Request.Form("createInvoice"),"t/f")
		
		asiUsers = Request.Form("asiUsers") ' expected
		oasiUsers = Request.Form("oasiUsers") ' expected
		aspAsiUsers = Request.Form("aspAsiUsers") ' expected
		aspOasiUsers = Request.Form("aspOasiUsers") ' expected
		doubleUsers = Request.Form("doubleUsers") ' expected
		tripleUsers = Request.Form("tripleUsers") ' expected
		assetUsers = Request.Form("assetUsers") ' expected
		
		asiCount = Request.Form("asiCount")
		oasiCount = Request.Form("oasiCount")
		aspAsiCount = Request.Form("aspAsiCount")
		aspOasiCount = Request.Form("aspOasiCount")
		doubleCount = Request.Form("doubleCount")
		tripleCount = Request.Form("tripleCount")
		double360Count = Request.Form("double360Count")
		assetCount = Request.Form("assetCount")
		assetTaskCount = Request.Form("assetTaskCount")
		assetPosCount = Request.Form("assetPosCount")
		if assetCount = null then assetCount=0
		if isNull(assetCount) then assetCount=0
		if assetCount="" then assetCount=0
		if assetTaskCount = null then assetTaskCount=0
		if isNull(assetTaskCount) then assetTaskCount=0
		if assetTaskCount="" then assetTaskCount=0
		if assetPosCount = null then assetPosCount=0
		if isNull(assetPosCount) then assetPosCount=0
		if assetPosCount="" then assetPosCount=0
		
		evaluatorCount = Request.Form("evaluatorCount")
		aspEvalCount = Request.Form("aspEvalCount")
		aUsers=asiCount: oUsers=oasiCount: aaUsers=aspAsiCount: aoUsers=aspOasiCount: eCount=evaluatorCount: aeCount=aspEvalCount

'		Message system not used.  No A-validation
'		Validation error codes
'		dim msgText(12)
		msgText(1) = "Group " & groupCode & " has been closed <font color='#009900'>successfully</font>."
		msgText(2) = "Please enter a numeric value for the number of Individual Inventories (ASI's) for the order."
		msgText(3) = "Please enter a numeric value for the number of Organizational Inventories (OASI's) for the order."
		msgText(4) = "Please enter a numeric value for the number of Double Inventories (ASI's&OASI's) for the order."
		msgText(5) = "Please enter a numeric value for the number of Situational Evaluations (ASSET's) for the order."
		msgText(6) = "Please enter a numeric value for the number of 360&deg; feedback group evaluator inventories (13EM and 13EF) for the order."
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
		rsDB.Open "UPDATE log.info SET dateClosed='" & formatDate(date()) & "', dateUpdated='" & formatDate(date()) & "' WHERE groupCode=" & groupCode,logConn,1,3
		if len(accountNotes) > 0 then
			rsDB.Open "UPDATE log.infoinfo SET notes='" & ProtectSQL(accountNotes) & "' FROM log.infoinfo INNER JOIN log.info ON infoinfo.logID=info.logID WHERE groupCode=" & groupCode,logConn,1,3
		else
			rsDB.Open "UPDATE log.infoinfo SET notes=null FROM log.infoinfo INNER JOIN log.info ON infoinfo.logID=info.logID WHERE groupCode=" & groupCode,logConn,1,3
		end if
		userInvArchiveSub groupCode 'remove user inventory tracking data from userInvTmp and userInvTmpDet tables
		taskText = "Group #" & groupCode & ", " & groupName & ", for group leader<br>" & leaderName & " has been closed <font color='#009900'>successfully</font> on " & now() & ".<br>&nbsp;<br>"
		taskText = taskText & "<table border='1' cellpadding='4' cellspacing='0'>"
		taskText = taskText & "<tr><th></th><th>ASIs</th><th>OASIs</th><th>A-ASIs</th><th>A-OASIs</th><th>ASSETs</th><th>ASSET-Ts</th><th>ASSET-Ps</th><th>360 Evaluators</th><th>A-360 Evaluators</th></tr>"
		taskText = taskText & "<tr><th style='text-align:left;'>Assessments Completed</th><td style='text-align:center;'>" & asiCount & "</td><td style='text-align:center;'>" & oasiCount & "</td><td style='text-align:center;'>" & aspAsiCount & "</td><td style='text-align:center;'>" & aspOasiCount & "</td><td style='text-align:center;'>" & assetCount & "</td><td style='text-align:center;'>" & assetTaskCount & "</td><td style='text-align:center;'>" & assetPosCount & "</td><td style='text-align:center;'>" & evaluatorCount & "</td><td style='text-align:center;'>" & aspEvalCount & "</td></tr>"
		taskText = taskText & "</table>"
'		++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++	Update online inventory access
		if not inventoryAllowed then ' no access allowed
			rsDB.Open "UPDATE log.info SET asiAllowed=0, oasiAllowed=0, assetAllowed=0, aspAsiAllowed=0, aspOasiAllowed=0 WHERE groupCode=" & groupCode,logConn,1,3			
		end if
		if inventoryAllowed then
			taskText = taskText & "Participants in this group <font color='#009900'>may log in</font> and use an inventory online.<br>"
			else
				taskText = taskText & "Participants in this group <font color='#990000'>may not log in</font> and use an inventory online.<br>"
		end if
'		Response.Write("<br>inventoryAllowed=" & inventoryAllowed)
		
'		++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'		+++++	Update online results Access
		if resultsAccess = "True" then resultsAccess = 1
		if resultsAccess = "False" then resultsAccess = 0		
		rsDB.Open "UPDATE log.info SET resultsAccess='" & resultsAccess & "' WHERE groupCode=" & groupCode,logConn,1,3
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
'			Find default account Terms and orderTypeID setting
			rsDB.Open "SELECT accountInfo.termsID, groupInfo.orderTypeID FROM records.accountInfo LEFT JOIN records.groupInfo ON accountInfo.ID=groupInfo.ID WHERE accountInfo.ID=" & ID, recordsConn,1,1
			if not rsDB.bof and not rsDB.eof then
				termsID = rsDB("termsID")
				orderTypeID = rsDB("orderTypeID")
			end if
			rsDB.close
			if not isNumeric(termsID) or termsID = "" then termsID = null
			if not isNumeric(orderTypeID) or orderTypeID = "" then orderTypeID = 1 ' For-Profit (Consultants, etc)
		
'			++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'			+++++	dim prices(5,x) array for pricing schedule set in ssi/functions_accounts
'			+++++	prices() needed by inventoryToCart() function
'			+++++	Add ASI,OASI,Double,ASSET and starter kit items to cart system
'			allDigitalOrder = inventoryToCart(orderTypeID,asiCount,oasiCount,doubleCount,assetCount,evaluatorCount,false,aspAsiCount,aspOasiCount,aspEvalCount,tripleCount,double360Count) ' functions_accounts
			allDigitalOrder = inventoryToCart(orderTypeID,asiCount,oasiCount,doubleCount,assetCount,assetTaskCount,assetPosCount,eCount,false,aspAsiCount,aspOasiCount,aeCount,tripleCount,double360Count) ' functions_accounts

			shipMethodID = 2 ' UPS ground ' checkNull(shipMethodID,"num")
			if allDigitalOrder then shipMethodID = 12 ' digital ' checkNull(shipMethodID,"num")
			
	'		+++++	Create estimated cost
			totalOrder = 0
'			totalInstruments = (prices(1,orderTypeID)*asiCount) + (prices(2,orderTypeID)*oasiCount) + (prices(3,orderTypeID)*assetCount) + (prices(4,orderTypeID)*doubleCount)
'			Add in evaluator inventories @ ASI price
'			totalInstruments = (prices(1,orderTypeID)*asiCount) + (prices(2,orderTypeID)*oasiCount) + (prices(3,orderTypeID)*assetCount) + (prices(4,orderTypeID)*doubleCount) + (prices(6,orderTypeID)*evaluatorCount)
'			totalInstruments = totalInstruments + (prices(7,orderTypeID)*aspAsiCount) + (prices(8,orderTypeID)*aspOasiCount) + (prices(10,orderTypeID)*tripleCount) + (prices(11,orderTypeID)*double360Count) + (prices(9,orderTypeID)*aspEvalCount)
			totalInstruments = (prices(1,orderTypeID)*asiCount) + (prices(2,orderTypeID)*oasiCount) + (prices(3,orderTypeID)*(assetCount+assetTaskCount+assetPosCount)) + (prices(4,orderTypeID)*doubleCount) + (prices(6,orderTypeID)*eCount)
			totalInstruments = totalInstruments + (prices(7,orderTypeID)*aspAsiCount) + (prices(8,orderTypeID)*aspOasiCount) + (prices(10,orderTypeID)*tripleCount) + (prices(11,orderTypeID)*double360Count) + (prices(9,orderTypeID)*aeCount)
			totalOrder = totalOrder + totalInstruments
			extraCost = 0
'			if starterKit then extraCost = extraCost + prices(5,orderTypeID)
			totalOrder = totalOrder + extraCost
			
'			++++++++++++++++++++++++++++++++++++++++++++++++++++++++
'			+++++	Add a new record to the orders DB and save info
			rsDB.CursorLocation = 3
			rsDB.Open "records.orders", recordsConn ,1 ,3 ' to orders table
			rsDB.Addnew ' vars set by ssi/cart_invoice

			rsDB("ID") = ID ' account.ID
			rsDB("orderTypeID") = checkNull(orderTypeID,"int")
			rsDB("groupCode") = checkNull(groupCode,"num")
			rsDB("groupName") = groupName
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
			orderID = rsDB("orderID") ' get new order number (Will be order #)
			rsDB.Close
	
'			comments stored in their own table
			comments = groupName ' & " group #" & groupCode & "."
			comments = comments & chr(13) & "Group " & groupCode & " was opened on " & FormatDateTime(dateCollected,vbShortDate) & " and closed on " & date() & "."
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

				rsDB.Open "records.orderDetails", recordsConn, 1, 3 ' save to orderDetails table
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
				SQL = "SELECT stats.* FROM stats.stats WHERE ID=1"
				rsDB.CursorLocation = 3
				rsDB.Open SQL,statsConn,1,3' statsConn in ssi/dbconn.asp
				if not rsDB.BOF and not rsDB.EOF then
					currentDate = rsDB("currentDate")
					
					rsDB("totalRecord1") = rsDB("totalRecord1") + 1
							
					rsDB.Update
									
					SQL = "SELECT monthID, monthlyData.record1,monthlyData.record2 FROM stats.monthlyData WHERE statDate='" & year(currentDate) & "-" & month(currentDate) & "-01'"
					rsDB2.Open SQL,statsConn,1,3
					if not rsDB2.BOF and not rsDB2.EOF then
						record1 = rsDB2("record1")
						if not isNumeric(record1) then record1 = 0
						rsDB2("record1") = record1 + 1
									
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

'		+++++	email a 'This group has closed' email to (group leader name) report?
'		Add a link on the confirmation page
'		if emailSummary then Response.Redirect("../" & application("cartFolder") & "/reports_group_summary.asp?task=closeGroup&gc=" & groupCode )
'		if emailSummary then taskText = taskText & "A group " & groupCode & " summary report has been emailed to " & leaderName & " at " & leaderEmail & " <font color='#009900'>successfully</font><br>&nbsp;<br>"
'		taskText = taskText & "<a href='../" & application("cartFolder") & "/reports_group_summary.asp?gc=" & groupCode & "' class='linkMed'>Click here to review then email the group " & groupCode & " summary report</a>"

'		+++++	email a 'This group has closed' email to (group leader name) report?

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
		userConfirmText = userConfirmText & "<a href='https://assess.connectiveleadership.com/" & application("cartFolder") & "/account_login.asp?task=login' class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_intranet.gif' width='18' height='18' border='0'>&nbsp;<b>Log into the CLI Certified Associates' Resource Center</b></a><br>"
		userConfirmText = userConfirmText & "<a href='https://assess.connectiveleadership.com/" & application("cartFolder") & "/reports_group_summary.asp?gc=" & groupCode & "' class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_reports_group.gif' alt='Group Summary Report' width='18' height='18' border='0'>&nbsp;<b>View the group " & groupCode & " summary report</b></a>&nbsp;<font class='fontSmall'>(Must be logged in to the CLI Certified Associates' Resource Center first)</font><br>"
		userConfirmText = userConfirmText & "<a href='https://assess.connectiveleadership.com/" & application("cartFolder") & "/group_menu.asp?gc=" & groupCode & "' class='linkMed'><img src='" & getServerImageUrl() & "images/system/icon_system_graphs.gif' alt='Graphs' width='18' height='18' border='0'>&nbsp;<b>View graphs available for group " & groupCode & "</b></a>&nbsp;<font class='fontSmall'>(Must be logged in to the CLI Certified Associates' Resource Center first)</font><br>"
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
			
		// accountNotes		
		var accountNotes = form.accountNotes.value;
		if ( accountNotes.length > 250 ) {
			alert("The comments text you entered is " + accountNotes.length + " characters long.  Please limit it to 250 characters.");
			form.accountNotes.focus();
			form.accountNotes.select();
			return (false);
			}
			
		return true;
		}// validate

//-->
</script>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormSelectFieldFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 14px; height: 19px; width: <%=tableWidth-20%>px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextFormatSmall { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: auto; width: 30px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 64px; width: 580px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>

</head>

<body background='../images/background.gif' bgproperties='fixed' leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<form method="post" action="<%=frameName%>.asp" name="editForm" id="editForm">
<input type="hidden" name="task" value="search">
<input type="hidden" name="ID" value="<%=ID%>">
<input type="hidden" name="groupName" value="<%=groupName%>">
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
	<td width='20'><img src='../images/spacer.gif' width="20" height="1"></td>
	<td width='150'><img src='../images/spacer.gif' width="150" height="1"></td>
	<td width='40'><img src='../images/spacer.gif' width="40" height="1"></td>
	<td width='<%=tableWidth-20-150-40%>'><img src='../images/spacer.gif' width='<%=tableWidth-20-150-40%>' height="1"></td>
  </tr>
<%
	call displayValidationMsg(eCode,true) ' functions_extras.asp
	
'		Display infoHtml	
		Response.Write("<tr><td colspan='" & colSpan & "'>" & infoHtml & "</td></tr>" & chr(10))
	
		if groupCode > 0 then ' group already selected, show info
		
		if groupTypeID = 2 then ' 360 feedback group
			if asi360Users > 0 then
				Response.Write("<tr><td colspan='" & colSpan & "'><font color='#" & application("graphColor360") & "'><b>Group " & groupCode & " is a 360&deg; feedback group</font></b><br>&nbsp;</td></tr>" & chr(10))
			end if
			if aspAsi360Users > 0 then
				Response.Write("<tr><td colspan='" & colSpan & "'><font color='#" & application("graphColor360") & "'><b>Group " & groupCode & " is an A-360&deg; feedback group</font></b><br>&nbsp;</td></tr>" & chr(10))
			end if
		end if
		
%>
		  <tr>
			<td colspan='<%=colSpan%>'><b>Group information:</b>
			<br><a href='groups_display.asp?groupCode=<%=groupCode%>' class='linkMed'>Group #<%=groupCode%>, <%=groupName%></a>
			<br>Group leader: <a href='leaders_edit.asp?ID=<%=ID%>' class='linkMed'><%=leaderName%></a>
			<br>Leaders email: <a href='mailto:<%=leaderEmail%>?subject=<%=application("companyInitials")%>:' class='linkMed'><%=leaderEmail%></a></td>
		  </tr>
<%			
'			if not isNull(accountNotes) and not groupClosed then
			if not groupClosed then
%>
				<tr>
				  <td colspan='<%=colSpan%>'>&nbsp;<br><b>Group <%=groupCode%> Log Entry notes: </b></td>
				</tr>
				<tr>
				  <td></td>
				  <td colspan='<%=colSpan-1%>'><textarea class='editFormTextAreaFormat' rows='2' name='accountNotes' cols='70' wrap='virtual'><%=accountNotes%></textarea></td>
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
		SQL = "SELECT info.ID, info.activeRecord, info.groupCode, info.groupName, info.dateClosed FROM log.info WHERE dateClosed IS NULL ORDER BY groupCode ASC"
'		Response.Write("<br>SQL=" & SQL )
		rsDB.Open SQL, logConn,1,1
		if not rsDB.bof and not rsDB.eof then
			Response.Write("<select name='groupCode' class='editFormSelectFieldFormat' onChange=""document.editForm.task.value='search';document.editForm.submit()"">" & chr(10))
			Response.Write("<option value='0'>- Select one of these open groups in the drop down menu to close</option>" & chr(10))
					
			while not rsDB.EOF ' display records
				groupCodeHtml = rsDB("groupCode")
				extraInfo = ""
				if not(CBool(rsDB("activeRecord"))) then extraInfo = "(In-active) "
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
		  </tr><!-- UNDER DEVELOPMENT 
		  <tr>
			<td valign='top'></td>
			<td colspan='<%=colSpan-1%>'><input type='checkbox' value='true' name='includeGraphs'<%if includeGraphs then Response.Write(" checked")%>>&nbsp;Yes, include information and links on graphs available for group <%=groupCode%> in the email</td>
		  </tr>-->
		  <input type='hidden' name='includeGraphs' value='false'>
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
			<td colspan='<%=colSpan-1%>'><input type='checkbox' value='true' name='createInvoice'<%if createInvoice then Response.Write(" checked")%>>&nbsp;<b>Yes, create an order</b></td>
		  </tr>
		  <tr>
			<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='6'></td>
		  </tr>
		  <tr>
			<td valign='top'></td>
			<td></b>Expected participants:</b></td>
			<td colspan='<%=colSpan-2%>'><%=formatS(asiUsers,"ASI","ASI's")%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<%=formatS(oasiUsers,"OASI","OASI's")%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<%=formatS(aspAsiUsers,"A-ASI","A-ASI's")%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<%=formatS(aspOasiUsers,"A-OASI","A-OASI's")%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;<%=formatS(assetUsers,"ASSET","ASSET's")%>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;Total:&nbsp;<%=asiUsers+oasiUsers+assetUsers+aspAsiUsers+asiOasiUsers%></td>
		  </tr>
		  <tr>
			<td colspan='<%=colSpan%>'><img src='../images/spacer.gif' width='10' height='6'></td>
		  </tr>
		  <tr>
			<td height='22'></td>
			<td></b>Actual participants:</b></td>
			<td><input class="editFormTextFormatSmall" type="text" size="4" name="asiCount" value="<%=asiCount%>" maxlength="6"></td>
			<td colspan='<%=colSpan-2%>'>ASI's</td>
		  </tr>
		  <tr>
			<td height='22'></td>
			<td></td>
			<td><input class="editFormTextFormatSmall" type="text" size="4" name="oasiCount" value="<%=oasiCount%>" maxlength="6"></td>
			<td colspan='<%=colSpan-2%>'>OASI's</td>
		  </tr>
		  <tr>
			<td height='22'></td>
			<td></td>
			<td><input class="editFormTextFormatSmall" type="text" size="4" name="aspAsiCount" value="<%=aspAsiCount%>" maxlength="6"></td>
			<td colspan='<%=colSpan-2%>'>A-ASI's</td>
		  </tr>
		  <tr>
			<td height='22'></td>
			<td></td>
			<td><input class="editFormTextFormatSmall" type="text" size="4" name="aspOasiCount" value="<%=aspOasiCount%>" maxlength="6"></td>
			<td colspan='<%=colSpan-2%>'>A-OASI's</td>
		  </tr>
		  <tr>
			<td height='22'></td>
			<td></td>
			<td><input class="editFormTextFormatSmall" type="text" size="4" name="doubleCount" value="<%=doubleCount%>" maxlength="6"></td>
			<td colspan='<%=colSpan-2%>'>Doubles</td>
		  </tr>
		  <tr>
			<td height='22'></td>
			<td></td>
			<td><input class="editFormTextFormatSmall" type="text" size="4" name="tripleCount" value="<%=tripleCount%>" maxlength="6"></td>
			<td colspan='<%=colSpan-2%>'>Triples</td>
		  </tr>
		  <tr>
			<td height='22'></td>
			<td></td>
			<td><input class="editFormTextFormatSmall" type="text" size="4" name="assetCount" value="<%=assetCount%>" maxlength="6"></td>
			<td colspan='<%=colSpan-2%>'>ASSET's</td>
		  </tr>
		  <tr>
			<td height='22'></td>
			<td></td>
			<td><input class="editFormTextFormatSmall" type="text" size="4" name="assetTaskCount" value="<%=assetTaskCount%>" maxlength="6"></td>
			<td colspan='<%=colSpan-2%>'>ASSET-T's</td>
		  </tr>
		  <tr>
			<td height='22'></td>
			<td></td>
			<td><input class="editFormTextFormatSmall" type="text" size="4" name="assetPosCount" value="<%=assetPosCount%>" maxlength="6"></td>
			<td colspan='<%=colSpan-2%>'>ASSET-P's</td>
		  </tr>
		  <tr>
			<td height='22'></td>
			<td></td>
			<td><input class="editFormTextFormatSmall" type="text" size="4" name="evaluatorCount" value="<%=evaluatorCount%>" maxlength="6"></td>
			<td colspan='<%=colSpan-2%>'>360 Evaluator's</td>
		  </tr>
		  <tr>
			<td height='22'></td>
			<td></td>
			<td><input class="editFormTextFormatSmall" type="text" size="4" name="aspEvalCount" value="<%=aspEvalCount%>" maxlength="6"></td>
			<td colspan='<%=colSpan-2%>'>A-360 Evaluator's</td>
		  </tr>
		  <tr>
			<td height='22'></td>
			<td></td>
			<td><input class="editFormTextFormatSmall" type="text" size="4" name="double360Count" value="<%=double360Count%>" maxlength="6"></td>
			<td colspan='<%=colSpan-2%>'>360 Doubles</td>
		  </tr>
		  <tr>
			<td height='22'></td>
			<td></td>
			<!--<td colspan='<%=colSpan-2%>'><%=formatS(asiCount+oasiCount+(2*doubleCount)+(3*tripleCount)+assetCount+assetTaskCount+assetPosCount+evaluatorCount+aspEvalCount+(2*double360Count)+aspAsiCount+aspOasiCount,"inventory has","inventories have")%> been used as part of this group</td>-->
			<td colspan='<%=colSpan-2%>'><%=formatS(asiCount+oasiCount+assetCount+assetTaskCount+assetPosCount+evaluatorCount+aspEvalCount+aspAsiCount+aspOasiCount,"inventory has","inventories have")%> been used as part of this group</td>
		  </tr>
		  <tr>
			<td valign='top'></td>
			<td colspan='<%=colSpan-1%>'><font class='fontSmall'>(An order will be created but not emailed.  Please review the order then email it to the client.)</td>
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
			<td colspan='<%=colSpan%>'><%=taskText%><img src='../images/system/icon_system_reports_group.gif' alt='Group Summary Report' width='18' height='18' border='0'>&nbsp;<%="<a href='../admin/groups_display.asp?search=yes&groupCode=" & groupCode & "' class='linkMed'>Click here to review then email the group " & groupCode & " summary report</a>"%></td>
		  </tr>
		  <tr>
			<td colspan='<%=colSpan%>'><%if emailLeaderOk then Response.Write("&nbsp;<br><img src='../images/system/icon_check.gif' width='18' height='18' border='0'>&nbsp;<b>This information has been emailed to " & leaderEmail & " <font color='#009900'>successfully</font>:</b><br>&nbsp;<br>" & userConfirmText)%></td>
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
