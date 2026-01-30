<%
'	Ver 3.2 2/20/2007
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true

'	This page is created as an A-variable which allows these functions:
'	1)	Page create through the autoCreate server scheduled task:
'		(page data assembled and emailed automatically)
'	2)	Page viewed by administrator:
'		(page data assembled and displayed with search and email options)
'	3)	Page emailed by administrator:
'		(page data assembled, extra text added, emailed and then display page with status message and search and email options)
	
%>
<!--#include virtual='/ssi/dbconn.asp'-->
<%

	dim cpGraphColor, cpGraphOverlayColor
	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")
	cpGraphColor = Replace(Request.Form("cpGraphColor"),"#","") & ""
	if cpGraphColor = "" then cpGraphColor = Replace(Request.QueryString("cpGraphColor"),"#","") & ""
	cpGraphOverlayColor = Replace(Request.Form("cpGraphOverlayColor"),"#","") & ""
	if cpGraphOverlayColor = "" then cpGraphOverlayColor = Replace(Request.QueryString("cpGraphOverlayColor"),"#","") & ""
	cpColorChange = Replace(Request.Form("cpColorChange"),"#","")

	dim rsDB, rsDB2, SQL
	if cpColorChange = "1" and session("memberID") > 0 then
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object
		Set rsDB2 = Server.CreateObject("ADODB.Recordset")' create recordset object
		SQL = "SELECT cpGraphColor from admin.cpColorSettings where cpID=" & session("memberID")
		rsDB.Open SQL, adminConn,0,1
		if not rsDB.BOF and not rsDB.EOF then ' record found
			SQL = "update admin.cpColorSettings set cpGraphColor='" & cpGraphColor & "',cpGraphOverlayColor='" & cpGraphOverlayColor & "' where cpID=" & session("memberID")
			rsDB2.Open SQL,adminConn,1,3
		else
			SQL = "insert into admin.cpColorSettings (cpID, cpGraphColor, cpGraphOverlayColor) values (" & session("memberID") & ",'" & cpGraphColor & "','" & cpGraphOverlayColor & "')"
			rsDB2.Open SQL,adminConn,1,3
		end if
		rsDB.close
		Set rsDB = Nothing
		Set rsDB2 = Nothing
	elseif cpColorChange <> "1" then
		Set rsDB = Server.CreateObject("ADODB.Recordset")' create recordset object
		SQL = "SELECT TOP 1 cpGraphColor,cpGraphOverlayColor from admin.cpColorSettings where cpID=" & session("memberID")
		rsDB.Open SQL, adminConn,0,1
		if not rsDB.BOF and not rsDB.EOF then ' record found
			cpGraphColor = rsDB("cpGraphColor") & ""
			cpGraphOverlayColor = rsDB("cpGraphOverlayColor") & ""
		end if
		rsDB.close
		Set rsDB = Nothing
	end if
	'if cpColorChange <> "1" then
		if isNull(cpGraphColor) or cpGraphColor="" then cpGraphColor=application("graphColorDefault")
		if isNull(cpGraphOverlayColor) or cpGraphOverlayColor="" then cpGraphOverlayColor=application("graphColorComposite")
	'end if
	
	imageUrl = "../" ' local web
	if session("onWeb") then imageUrl = "https://" & application("domainName") & "/"
	URLArray = Split(Request.ServerVariables("URL"), "/")
	if URLArray(1) = "_stage" then imageUrl = imageUrl & URLArray(1) & "/"
	
	ID = Request.QueryString("ID") ' request for a single record 13R,13O,13A, or 13C
	PGRAPH = Request.QueryString("PGRAPH") '99=From PHP -> createPolarGraph.PHP	
	PGRAPH = 99 'JWTEMP
'	if ID = "" or not isNumeric(ID) then Response.Redirect("../admin/inventory.asp?msgCode=1&search=hold")
	
	comID = Request.QueryString("comID") ' record to compare against
'	if comID = "" or not isNumeric(comID) then Response.Redirect("../admin/inventory.asp?msgCode=1&search=hold")

	autoCreate = false ' use true for testing
	select case task
		case "auto"
			autoCreate = true
			
		case "current" ' current overlay graph requested
			autoCreate = true
		'	check for email address
			
		case else ' verify admin logged in
'response.write("<br><b>member=" & session("memberAccess") & ", pass=" &  session("passAccess") & ", id=" & ID & " &, comid=" & comID & "</b>" )
			if not session("memberAccess") and not session("passAccess") then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
		'	if not validateAccess(ID) then ' no admin or member clearance, look for individual
'				look for logged in participant
		'		if session("resultsAccess") then ' participant logged in
'					Verify ID is for this participant				
		'			if ID <> session("asiID") then response.redirect("../messages.asp?msgCode=3&task=logout")
		'			else ' no participant logged in
		'				response.redirect("../messages.asp?msgCode=3&task=logout")
		'		end if
		'	end if
			
		'	if not validateAccess(comID) then ' no admin or member clearance, look for individual
'				look for logged in participant
		'		if session("resultsAccess") then ' participant logged in
'					Verify ID is for this participant				
		'			if ID <> session("asiID") then response.redirect("../messages.asp?msgCode=3&task=logout")
		'			else ' no participant logged in
		'				response.redirect("../messages.asp?msgCode=3&task=logout")
		'		end if
		'	end if

	end select
	
'	if not session("passAccess") then Response.Redirect("../admin/login.asp?task=logout")
'	if not session("memberAccess") and not session("passAccess") then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
%>

	<!--#include virtual='/ssi/functions_extras.asp'-->

	<!--#include virtual='/ssi/functions_formatting.asp'-->
		
	<!--#include virtual='/ssi/display_style_scores.asp'-->

	<!--#include virtual='/ssi/graph_overlay.asp'-->

<%		
'	+++++	Define page vars
	frameName = "graph_setup_overlay"
	tableWidth = 700
	colspan = 2
	
	emailTableWidth = tableWidth
	emailColSpan = colSpan
	
	pageTitle = "Graph"

	set rsDB = Server.CreateObject("ADODB.Recordset")
	set rsDB2 = Server.CreateObject("ADODB.Recordset")
	set rsDBcp = Server.CreateObject("ADODB.Recordset")
	
	sub noRecords(idNum)
		set rsDB = nothing
		set rsDB2 = nothing
		set rsDBcp = nothing
		if not session("adminAccess") then
			Response.Redirect("../kb/menu_inventory_cp.asp?msgCode=2&idNum=" & idNum)
		else
			if session("passAccess") then Response.Redirect("../kb/menu_inventory.asp?msgCode=2&idNum=" & idNum)
			Response.Redirect("../" & application("cartFolder") & "/account.asp?msgCode=10&eCode=" & idNum)
		end if
	end sub
	
	sub privacyRecordsCP(idNum)
		if not session("adminAccess") then
			set rsDB = nothing
			set rsDB2 = nothing
			set rsDBcp = nothing
			Response.Redirect("../kb/menu_inventory_cp.asp?msgCode=3&idNum=" & idNum)
		end if
	end sub
	
	sub invalidRecordsCP(idNum)
		if not session("adminAccess") then
			set rsDB = nothing
			set rsDB2 = nothing
			set rsDBcp = nothing
			Response.Redirect("../kb/menu_inventory_cp.asp?msgCode=4&idNum=" & idNum)
		end if
	end sub
	
	sub invalidGroupCP(idNum)
		if not session("adminAccess") then
			set rsDB = nothing
			set rsDB2 = nothing
			set rsDBcp = nothing
			Response.Redirect("../kb/menu_inventory_cp.asp?msgCode=5&idNum=" & idNum)
		end if
	end sub
	
	sub validateCP(groupCode, rID, chgSess)
		if not session("adminAccess") then
			if not session("memberAccess") and not session("passAccess") then
				session("memberID") = 0
				session("memberAccess") = false
				session("passAccess") = false
				Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
			end if
			SQLchk = "select * from log.info where groupCode = '" & groupCode & "' and id = '" & session("memberID") &"'"
			rsDBcp.Open SQLchk, logConn, 0,1
			if rsDBcp.BOF and rsDBcp.EOF then ' no record found therefore invalid group for CP
				rsDBcp.Close
				if chgSess=1 then
					call invalidRecordsCP(rID)
				else
					call invalidGroupCP(rID)
				end if
			else
				if chgSess=1 then
					session("memberGroupCode") = groupCode
				end if
				rsDBcp.Close
			end if
		end if
	end sub
	
	if Request.QueryString("navForm") = "yes" then ' came from navigation instant compare
		ID = Trim(uCase(Request.Form("overlayRecord1")))
		comID = Trim(uCase(Request.Form("overlayRecord2")))
		
		
		session("overlayRecord1") = ID 'overlayRecord1
		session("overlayRecord2") = comID 'overlayRecord2
		
		if ID <> "" and len(ID) > 2 then ' look for a group composite request
			if right(ID,1) = "G" or right(ID,1) = "M" or right(ID,1) = "F" or right(ID,2) = "GO" or right(ID,2) = "MO" or right(ID,2) = "FO" then
				newGroupCode = ""
				lblVersion = "13"
				for c = 1 to len(ID) ' parse out group code and lbl version
					if isNumeric(mid(ID,c,1)) then ' add a number to create the groupCode
						newGroupCode = newGroupCode & mid(ID,c,1)
					else ' add a letter to create the lblVersion
						lblVersion = lblVersion & mid(ID,c,1)
					end if
				next
				ID = ""
			end if
		end if
		
		if comID <> "" and len(comID) > 2 then ' look for a group composite request
			if right(comID,1) = "G" or right(comID,1) = "M" or right(comID,1) = "F" or  right(comID,2) = "GO" or right(comID,2) = "MO" or right(comID,2) = "FO" then
				comNewGroupCode = ""
				comlblVersion = "13"
				for c = 1 to len(comID) ' parse out group code and lbl version
					if isNumeric(mid(comID,c,1)) then ' add a number to create the groupCode
						comNewGroupCode = comNewGroupCode & mid(comID,c,1)
					else ' add a letter to create the lblVersion
						comlblVersion = comlblVersion & mid(comID,c,1)
					end if
				next
				comID = ""
			end if
		end if
				
'response.write("<br><b>YES: member=" & session("memberAccess") & ", pass=" &  session("passAccess") & ", id=" & ID & " &, comid=" & comID & ", newid=" & newGroupCode & ", newcomid=" & comNewGroupCode & "</b>" )
	end if
	
	if ID <> "" and isNumeric(ID) and session("passAccess") then ' ID passed in through ASI Admin system
		session("menuIdNum") = ID ' Put ID in nav menu search field
'		onLoadMenu = "parent.nav.document.menuIdNum.searchText.value='" & ID & "';"
		onLoadMenu = ""
	end if
	
'	+++++	Common html blocks
	iconCheck = "<img src='" & getServerImageUrl() & "images/system/icon_check.gif'>"
	iconEx = "<img src='" & getServerImageUrl() & "images/system/icon_ex.gif'>"
	
	if lCase(left(ID,1)) = "c" then ID = mid(ID,2) & "c"' c123 or 123c will work
	if lCase(left(comID,1)) = "c" then comID = mid(comID,2) & "c"
	
	if lCase(left(ID,1)) = "a" then ID = mid(ID,2) & "a"' a123 or 123a will work
	if lCase(left(comID,1)) = "a" then comID = mid(comID,2) & "a"

'	+++++++++++ get overlayRecord1 data ++++++++++
	if ID <> "" then ' a single 13R,13O,13A, or 13C : ASI ID# from admin link URL
'		if not session("passAccess") then call noRecords(0) ' ID only from admin
			
		select case lCase(right(ID,1))
			case "c" ' database composite

				IDcustom = true
				compositeID = left(ID,(len(ID)-1))
				if not isNumeric(compositeID) then call noRecords(ID)
				
'				StanDev table used ??? not sure 2/2/7
				SQL = "SELECT composites.*, stanDev.sdAge, stanDev.sdEdu FROM composites.composites INNER JOIN composites.stanDev ON composites.compositeID = stanDev.compositeID WHERE lblVersion='13C' AND composites.compositeID = " & compositeID
'				Response.Write("<br>SQL=" & SQL )
				rsDB.Open SQL,comConn,0,1
				if rsDB.BOF and rsDB.EOF then ' no record found
					rsDB.Close
					call noRecords(ID)
				end if

				lblVersion = "13C" ' rsDB("lblVersion") ' 13C
				groupCode = rsDB("groupCode")
				call validateCP(groupCode, ID, 1)

				title = rsDB("title")
				buildText = rsDB("buildText")
				rCount = rsDB("comCount")
				genderM = 0
				genderF = 0
				genderU = 0
						
				call getScores() '../ssi/display_style_scores.asp
				scores(1,0) = formatNumber(scores(1,0),2) ' cMean
				avgAge = roundOne(rsDB("avgAge"))
				avgEdu = roundOne(rsDB("avgEdu"))

'				Standard dev info, calculated from criteria data set when composite initially created.
				showSD = false
				sdAge = roundOne(rsDB("sdAge"))
				sdEdu = roundOne(rsDB("sdEdu"))
				
				printLinkUrl = "?passLevel=dbCompResults&view=true&ID=" & compositeID' & "&lastName=" & server.URLEncode(lastName) 
				rsDB.Close
				
			case "a" ' ASSET
				IDasset = true
				assetID=ID
				if ucase(right(ID,2))="TA" then assetID=left(ID,(len(ID)-2)):sfx="TA"
				if ucase(right(ID,2))="PA" then assetID=left(ID,(len(ID)-2)):sfx="PA"
				if assetID=ID and ucase(right(ID,1))="A" then assetID=left(ID,(len(ID)-1)):sfx="A"
				if not isNumeric(assetID) then call noRecords(ID)
				
				SQL = "SELECT contact.*, style1, style2, style3, style4, style5, style6, style7, style8, style9, cMean, zip, city, state FROM asset.contact LEFT JOIN asset.userInfo ON contact.ID = userInfo.ID WHERE (contact.ID = " & assetID & ")"
		'		if not session("adminAccess") then SQL = SQL & " AND groupCode=" & session("groupCode")
				'Response.Write("<br>SQL=" & SQL ):response.end
				rsDB.Open SQL, assetConn, 0,1
				if rsDB.BOF and rsDB.EOF then ' no record found
					rsDB.Close
					call noRecords(ID)
				end if
		
				lblVersion = "13" & sfx
				groupCode = rsDB("groupCode")
				call validateCP(groupCode, ID, 1)
				
				firstName = rsDB("firstName")
				lastName = rsDB("lastName")

				full_name = firstName & " " & lastName
				if full_name = " " then full_name = "Name unknown"
				
				call getScores()'../ssi/display_style_scores.asp
				scores(1,0) = formatNumber(scores(1,0),2) ' cMean
							
				showSD = false
			
				if isNull(lastName) then lastName = ""
				printLinkUrl = "?passLevel=assetResults&view=true&ID=" & assetID & "&lastName=" & server.URLEncode(lastName) 
				rsDB.Close
				
			case else ' 13R,13O,13AR,13AO
				if not isNumeric(ID) then call noRecords(ID)
				
				SQL = "SELECT contact.*, style1, style2, style3, style4, style5, style6, style7, style8, style9, cMean, zip, city, state, demog.sex, demog.age, demog.completed_education FROM (instruments.contact INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID) INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE (contact.ID = " & ID & ")"
		'		if not session("passAccess") then SQL = SQL & " AND groupCode=" & session("memberGroupCode")
		'		if not session("adminAccess") then SQL = SQL & " AND groupCode=" & session("groupCode")
'				Response.Write("<br>SQL=" & SQL )
				rsDB.Open SQL, instConn, 0,1
				if rsDB.BOF and rsDB.EOF then ' no record found
					rsDB.Close
					call noRecords(ID)
				end if
				if rsDB("personalPrivacy") and not session("adminAccess") then ' no record found if accessing privacy record
					rsDB.Close
					call privacyRecordsCP(ID)
				end if
		
				lblVersion = rsDB("lblVersion")
				groupCode = rsDB("groupCode")
				call validateCP(groupCode, ID, 1)

				firstName = rsDB("firstName")
				lastName = rsDB("lastName")

				full_name = firstName & " " & lastName
				if full_name = " " then full_name = "Name unknown"

				sexHtml = "U"
				if rsDB("sex") = 1 then sexHtml = "M" ' 1=male
				if rsDB("sex") = 2 then sexHtml = "F" ' 2=Female
				age = rsDB("age")
				edu = rsDB("completed_education")
				
				call getScores()'../ssi/display_style_scores.asp
				scores(1,0) = formatNumber(scores(1,0),2) ' cMean
			
				if isNull(lastName) then lastName = ""
				printLinkUrl = "?passLevel=results&view=true&ID=" & ID & "&lastName=" & server.URLEncode(lastName)
				rsDB.Close
				
		end select ' IDcustom
		
	else ' look for 13EG,13EM,13EF,13G,13M,13F,13GO,13MO,13FO (special case 13MF & 13MFO)
'		Verify groupCode, either session("memberGroupCode") or Request.QueryString("ng") must be set
		if Request.QueryString("ng") <> "" then newGroupCode = Request.QueryString("ng") ' request coming from Admin
					
		if newGroupCode <> "" and isNumeric(newGroupCode) then ' new group code exists
			groupCode = newGroupCode ' admin only
			if session("adminAccess") then
				if not session("passAccess") then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
			end if

		else ' no new group code, use session var, member access
			if not session("memberAccess") then call noRecords(0)
			groupCode = session("memberGroupCode")
'			Validate this member can access this record
'			if not validateLeader(session("memberID"),groupCode,0) then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
		end if
		if groupCode = "" or not isNumeric(groupCode) then call noRecords(0)
		
'			Verify lblVersion
		if Request.QueryString("lbl") <> "" then lblVersion = Request.QueryString("lbl") ' request coming from resource center or admin
		if lblVersion = "" or left(lblVersion,2) <> "13" then call noRecords(0) ' not valid

		printLinkUrl = "?passLevel=results&view=true&ID=0&gc=" & groupCode & "&lbl=" & lblVersion

	end if ' ID <> ""
	
'	+++++++++++ get overlayRecord2 (overlay) data ++++++++++
	if comID <> "" then ' a single 13R,13O,13A, or 13C : ASI ID# from admin link URL
	'	if not session("passAccess") then call noRecords(0) ' ID only from admin

		select case lCase(right(comID,1))
			case "c" ' database composite
			
				comIDcustom = true
				comCompositeID = left(comID,(len(comID)-1))
				if not isNumeric(comCompositeID) then call noRecords(comID)
			
'				StanDev table used ??? not sure 2/2/7
				SQL = "SELECT composites.*, stanDev.sdAge, stanDev.sdEdu FROM composites.composites INNER JOIN composites.stanDev ON composites.compositeID = stanDev.compositeID WHERE lblVersion='13C' AND composites.compositeID = " & comCompositeID
'				Response.Write("<br>SQL=" & SQL )
				rsDB2.Open SQL, comConn, 0,1
				if rsDB2.BOF and rsDB2.EOF then ' no record found
					rsDB2.Close
					call noRecords(comID)
				end if
										
				comlblVersion = "13C" ' rsDB2("lblVersion") ' 13C
				comgroupCode = rsDB2("groupCode")
				call validateCP(comgroupCode, comID, 1)

				comTitle = rsDB2("title")
				comBuildText = rsDB2("buildText")
				comrCount = rsDB2("comCount")
				comGenderM = 0
				comGenderF = 0
				comGenderU = 0
				
				for c = 1 to 9
					scores(2,c) = addZero(rsDB2("style" & c))
				next
				scores(2,0) = formatNumber(rsDB2("cMean"),2) ' cMean
				comAvgAge = roundOne(rsDB2("avgAge"))
				comAvgEdu = roundOne(rsDB2("avgEdu"))

'				Standard dev info, calculated from criteria data set when composite initially created.
				showSD = false
				comsdAge = roundOne(rsDB2("sdAge"))
				comsdEdu = roundOne(rsDB2("sdEdu"))
				
				printLinkUrl2 = "?passLevel=dbCompResults&view=true&ID=" & comCompositeID' & "&lastName=" & server.URLEncode(comLastName) 
				rsDB2.Close
				
			case "a" ' ASSET
				comIDasset = true
				comAssetID=comID
				if ucase(right(comID,2))="TA" then comAssetID=left(comID,(len(comID)-2)):sfx="TA"
				if ucase(right(comID,2))="PA" then comAssetID=left(comID,(len(comID)-2)):sfx="PA"
				if comAssetID=comID and ucase(right(comID,1))="A" then comAssetID=left(comID,(len(comID)-1)):sfx="A"
				if not isNumeric(comAssetID) then call noRecords(comAssetID)

				SQL = "SELECT contact.*, style1, style2, style3, style4, style5, style6, style7, style8, style9, cMean, zip, city, state FROM asset.contact LEFT JOIN asset.userInfo ON contact.ID = userInfo.ID WHERE (contact.ID = " & comAssetID & ")"
		'		if not session("adminAccess") then SQL = SQL & " AND groupCode=" & session("groupCode")
	'			Response.Write("<br>SQL=" & SQL )
				rsDB2.Open SQL, assetConn, 0,1
				if rsDB2.BOF and rsDB2.EOF then ' no record found
					rsDB2.Close
					call noRecords(comID)
				end if
				
				comlblVersion = "13" & sfx
				comgroupCode = rsDB2("groupCode")
				call validateCP(comgroupCode, comAssetID, 1)

				comfirstName = rsDB2("firstName")
				comlastName = rsDB2("lastName")

				comFull_name = comfirstName & " " & comlastName
				if comFull_name = " " then comFull_name = "Name unknown"
				
				for c = 1 to 9
					scores(2,c) = addZero(rsDB2("style" & c))
				next
				scores(2,0) = formatNumber(rsDB2("cMean"),2) ' cMean
		
				showSD = false
			
				if isNull(comlastName) then comlastName = ""
				printLinkUrl2 = "?passLevel=assetResults&view=true&ID=" & comAssetID & "&lastName=" & server.URLEncode(comLastName) 
				rsDB2.Close
				
			case else ' 13R,13O,13AR,13AO
				if not isNumeric(comID) then call noRecords(comID)
				
				SQL = "SELECT contact.*, style1, style2, style3, style4, style5, style6, style7, style8, style9, cMean, zip, city, state, demog.sex, demog.age, demog.completed_education FROM (instruments.contact INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID) INNER JOIN instruments.demog ON contact.ID=demog.ID WHERE (contact.ID = " & comID & ")"
		'		if not session("adminAccess") then SQL = SQL & " AND groupCode=" & session("groupCode")
	'			Response.Write("<br>SQL=" & SQL )
				rsDB2.Open SQL, instConn, 0,1
				if rsDB2.BOF and rsDB2.EOF then ' no record found
					rsDB2.Close
					call noRecords(comID)
				end if
				if rsDB2("personalPrivacy") and not session("adminAccess") then ' no record found if accessing privacy record
					rsDB2.Close
					call privacyRecordsCP(comID)
				end if
		
				comlblVersion = rsDB2("lblVersion")
				comgroupCode = rsDB2("groupCode")
				call validateCP(comgroupCode, comID, 1)

				comfirstName = rsDB2("firstName")
				comlastName = rsDB2("lastName")

				comFull_name = comfirstName & " " & comlastName
				if comFull_name = " " then comFull_name = "Name unknown"
				
				comSexHtml = "U"
				if rsDB2("sex") = 1 then comSexHtml = "M" ' 1=male
				if rsDB2("sex") = 2 then comSexHtml = "F" ' 2=Female
				comAge = rsDB2("age")
				comEdu = rsDB2("completed_education")
				
				for c = 1 to 9
					scores(2,c) = addZero(rsDB2("style" & c))
				next
				scores(2,0) = formatNumber(rsDB2("cMean"),2) ' cMean
			
				if isNull(comlastName) then comlastName = ""
				printLinkUrl2 = "?passLevel=results&view=true&ID=" & comID & "&lastName=" & server.URLEncode(comLastName)
				rsDB2.Close
		end select' comIDcustom = true
		
	else ' look for 13EG,13EM,13EF,13G,13M,13F,13GO,13MO,13FO (special case 13MF & 13MFO)
'		Verify groupCode, either session("memberGroupCode") or Request.QueryString("ng") must be set
		if Request.QueryString("comng") <> "" then comNewGroupCode = Request.QueryString("comng") ' request coming from Admin
		
		if comNewGroupCode <> "" and isNumeric(comNewGroupCode) then ' new group code exists
			comGroupCode = comNewGroupCode ' admin only or cp
			if not session("adminAccess") then
				if not session("memberAccess") and not session("passAccess") then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
			else
				if not session("passAccess") then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
			end if

		else ' no new group code, use session var, member access
			if not session("memberAccess") then call noRecords(0)
			comGroupCode = session("memberGroupCode")
'			Validate this member can access this record
'			if not validateLeader(session("memberID"),groupCode,0) then Response.Redirect("../" & application("cartFolder") & "/account_login.asp?task=logout")
		end if
		if comGroupCode = "" or not isNumeric(comGroupCode) then call noRecords(0)
		
'		Verify comLblVersion
		if Request.QueryString("comlbl") <> "" then comLblVersion = Request.QueryString("comlbl") ' request coming from resource center or admin
		if comLblVersion = "" or left(comLblVersion,2) <> "13" then call noRecords(0) ' not valid

		printLinkUrl2 = "?passLevel=results&view=true&ID=0&gc=" & comGroupCode & "&lbl=" & comLblVersion

	end if ' comID <> "" 

	'validate group code is CP's
	if newGroupCode <> "" then
		call validateCP(newGroupCode, newGroupCode, 0)
	end if
	if comNewGroupCode <> "" then
		call validateCP(comNewGroupCode, comNewGroupCode, 0)
	end if

'	ID or lblVersion & groupCode set at this point
'	comID or comLblVersion & comGroupCode set at this point
	
'	Default graph colors and showName	
	graphColor = application("graphColorDefault")
	graphOverlayColor = application("graphColorComposite")
	showName = false ' do not display participant personal info, will be set by graph.asp
	brushStyle = 0 ' solid
	brushStyle2 = 0 ' solid

	subAdminID = 0
	if session("passAccess") then subAdminID = session("adminID")
	if subAdminID = 0 and not session("adminAccess") then
		'SQL = "SELECT settings.graphColor, settings.graphOverlayColor, settings.showName FROM settings WHERE settings.graphColor <> """" " & " LIMIT 1"
		SQL = "SELECT TOP 1 settings.graphColor, settings.graphOverlayColor, settings.showName FROM admin.settings"
	else
		SQL = "SELECT settings.graphColor, settings.graphOverlayColor, settings.showName FROM admin.settings WHERE ID = " & subAdminID
	end if
	rsDB.Open SQL, adminConn,0,1
	if not rsDB.BOF and not rsDB.EOF then ' record found
'		if not isNull(rsDB("graphColor")) then graphColor = rsDB("graphColor")
'		if not isNull(rsDB("graphOverlayColor")) then graphOverlayColor = rsDB("graphOverlayColor")
		showName = rsDB("showName")
		if subAdminID > 0 then 'admin
			if not isNull(rsDB("graphColor")) then
				if cpGraphColor = "" then cpGraphColor = rsDB("graphColor") & ""
			end if
			if not isNull(rsDB("graphOverlayColor")) then
				if cpGraphOverlayColor = "" then cpGraphOverlayColor = rsDB("graphOverlayColor") & ""
			end if
		end if
	end if
	rsDB.Close

	select case lblVersion ' overlayRecord1
		case "13R"
			graphVersion = "Individual Inventory (ASI)"
			if showName then graphVersion = full_name & "<br>" & graphVersion
			graphColor = application("graphColorDefault")
			if sexHtml = "M" then graphColor = application("graphColorAsiM")
			if sexHtml = "F" then graphColor = application("graphColorAsiF")
			
		case "13AR"
			graphVersion = "Aspirational Individual Inventory (A-ASI)"
			if showName then graphVersion = full_name & "<br>" & graphVersion
			graphColor = application("graphColorDefault")
			if sexHtml = "M" then graphColor = application("graphColorAsiM")
			if sexHtml = "F" then graphColor = application("graphColorAsiF")
			
		case "13O"
			graphVersion = "Organizational Inventory (OASI)"
			if showName then graphVersion = full_name & "<br>" & graphVersion
			graphColor = application("graphColorDefault")
			if sexHtml = "M" then graphColor = application("graphColorOasiM")
			if sexHtml = "F" then graphColor = application("graphColorOasiF")
			
		case "13AO"
			graphVersion = "Aspirational Organizational Inventory (A-OASI)"
			if showName then graphVersion = full_name & "<br>" & graphVersion
			graphColor = application("graphColorDefault")
			if sexHtml = "M" then graphColor = application("graphColorOasiM")
			if sexHtml = "F" then graphColor = application("graphColorOasiF")
			
		case "13EG"
			graphVersion = "Evaluation Group Composite graph (360&deg; ASI)"
			if ID = "" then extraWhereSql = " AND (lblVersion='13EM' OR lblVersion='13EF')" ' calculate composite
			graphColor = application("graphColor360")
			
		case "13AEG"
			graphVersion = "Aspirational Evaluation Group Composite graph (A-360&deg; ASI)"
			if ID = "" then extraWhereSql = " AND (lblVersion='13AEM' OR lblVersion='13AEF')" ' calculate composite
			graphColor = application("graphColor360")
			
		case "13EM"
			graphVersion = "Male Evaluation Composite graph (360&deg; ASI)"
			if ID = "" then
				extraWhereSql = " AND ((lblVersion='13EM' OR lblVersion='13EF') AND sex=1)" ' calculate composite
				else ' ID SET
					graphVersion = "Male Evaluation Inventory (360&deg; ASI)"
					if showName then graphVersion = full_name & "<br>" & graphVersion			
			end if
			graphColor = application("graphColor360M")
			
		case "13AEM"
			graphVersion = "Aspirational Male Evaluation Composite graph (A-360&deg; ASI)"
			if ID = "" then
				extraWhereSql = " AND ((lblVersion='13AEM' OR lblVersion='13AEF') AND sex=1)" ' calculate composite
				else ' ID SET
					graphVersion = "Male Evaluation Inventory (360&deg; ASI)"
					if showName then graphVersion = full_name & "<br>" & graphVersion			
			end if
			graphColor = application("graphColor360M")
			
		case "13EF"
			graphVersion = "Female Evaluation Composite graph (360&deg; ASI)"
			if ID = "" then
				extraWhereSql = " AND ((lblVersion='13EM' OR lblVersion='13EF') AND sex=2)" ' calculate composite
				else ' ID SET
					graphVersion = "Female Evaluation Inventory (360&deg; ASI)"
					if showName then graphVersion = full_name & "<br>" & graphVersion
			end if
			graphColor = application("graphColor360F")
			
		case "13AEF"
			graphVersion = "Aspirational Female Evaluation Composite graph (A-360&deg; ASI)"
			if ID = "" then
				extraWhereSql = " AND ((lblVersion='13AEM' OR lblVersion='13AEF') AND sex=2)" ' calculate composite
				else ' ID SET
					graphVersion = "Female Evaluation Inventory (360&deg; ASI)"
					if showName then graphVersion = full_name & "<br>" & graphVersion
			end if
			graphColor = application("graphColor360F")
			
		case "13G"
			graphVersion = "Group Composite graph (ASI)"
			extraWhereSql = " AND lblVersion='13R'" ' calculate composite
			graphColor = application("graphColorAsiComp") ' graphColor = "cccccc"
			
		case "13AG"
			graphVersion = "Aspirational Group Composite graph (A-ASI)"
			extraWhereSql = " AND lblVersion='13AR'" ' calculate composite
			graphColor = application("graphColorAsiComp") ' graphColor = "cccccc"
		
		case "13M"
			graphVersion = "Male Composite graph (ASI)"
			extraWhereSql = " AND lblVersion='13R' AND sex=1" ' calculate composite
			graphColor = application("graphColorAsiComp")
			graphColor2 = application("graphColorAsiM")
			brushStyle = 4
		
		case "13AM"
			graphVersion = "Aspirational Male Composite graph (A-ASI)"
			extraWhereSql = " AND lblVersion='13AR' AND sex=1" ' calculate composite
			graphColor = application("graphColorAsiComp")
			graphColor2 = application("graphColorAsiM")
			brushStyle = 4
		
		case "13F"
			graphVersion = "Female Composite graph (ASI)"
			extraWhereSql = " AND lblVersion='13R' AND sex=2" ' calculate composite
			graphColor = application("graphColorAsiComp")
			graphColor2 = application("graphColorAsiF")
			brushStyle = 4
		
		case "13AF"
			graphVersion = "Aspirational Female Composite graph (A-ASI)"
			extraWhereSql = " AND lblVersion='13AR' AND sex=2" ' calculate composite
			graphColor = application("graphColorAsiComp")
			graphColor2 = application("graphColorAsiF")
			brushStyle = 4
		
		case "13GO"
			graphVersion = "Group Composite graph (OASI)"
			extraWhereSql = " AND lblVersion='13O'" ' calculate composite
			graphColor = application("graphColorOasiComp")
		
		case "13AGO"
			graphVersion = "Aspirational Group Composite graph (A-OASI)"
			extraWhereSql = " AND lblVersion='13AO'" ' calculate composite
			graphColor = application("graphColorOasiComp")
		
		case "13MO"
			graphVersion = "Male Composite graph (OASI)"
			extraWhereSql = " AND lblVersion='13O' AND sex=1" ' calculate composite
			graphColor = application("graphColorOasiComp")
			graphColor2 = application("graphColorAsiM")
			brushStyle = 4
		
		case "13AMO"
			graphVersion = "Aspirational Male Composite graph (A-OASI)"
			extraWhereSql = " AND lblVersion='13AO' AND sex=1" ' calculate composite
			graphColor = application("graphColorOasiComp")
			graphColor2 = application("graphColorAsiM")
			brushStyle = 4
	
		case "13FO"
			graphVersion = "Female Composite graph (OASI)"
			extraWhereSql = " AND lblVersion='13O' AND sex=2" ' calculate composite
			graphColor = application("graphColorOasiComp")
			graphColor2 = application("graphColorAsiF")
			brushStyle = 4
	
		case "13AFO"
			graphVersion = "Aspirational Female Composite graph (A-OASI)"
			extraWhereSql = " AND lblVersion='13AO' AND sex=2" ' calculate composite
			graphColor = application("graphColorOasiComp")
			graphColor2 = application("graphColorAsiF")
			brushStyle = 4
		
		case "13C"
			graphVersion = "Database Composite"
			if showName then graphVersion = "Database Composite ID# " & ID & "<br>" & title
			graphColor = application("graphColorComposite")
		
		case "13A"
			graphVersion = "Situational Inventory (ASSET)"
			if showName then graphVersion = full_name & "<br>" & graphVersion
			graphColor = application("graphColorAsset")
		
		case "13TA"
			graphVersion = "Situational Inventory (Asset-T)"
			if showName then graphVersion = full_name & "<br>" & graphVersion
			graphColor = application("graphColorAsset")
		
		case "13PA"
			graphVersion = "Situational Inventory (Asset-P)"
			if showName then graphVersion = full_name & "<br>" & graphVersion
			graphColor = application("graphColorAsset")
			
		case else
			 call noRecords(0) ' invalid lblVersion
			 
	end select
	
	select case comlblVersion ' overlayRecord2
		case "13R"
			comGraphVersion = "Individual Inventory (ASI)"
			if showName then comGraphVersion = comfull_name & "<br>" & comGraphVersion
			graphOverlayColor = application("graphColorDefault")
			if comSexHtml = "M" then graphOverlayColor = application("graphColorAsiM")
			if comSexHtml = "F" then graphOverlayColor = application("graphColorAsiF")
		
		case "13AR"
			comGraphVersion = "Aspirational Individual Inventory (A-ASI)"
			if showName then comGraphVersion = comfull_name & "<br>" & comGraphVersion
			graphOverlayColor = application("graphColorDefault")
			if comSexHtml = "M" then graphOverlayColor = application("graphColorAsiM")
			if comSexHtml = "F" then graphOverlayColor = application("graphColorAsiF")
		
		case "13O"
			comGraphVersion = "Organizational Inventory (OASI)"
			if showName then comGraphVersion = comfull_name & "<br>" & comGraphVersion
			graphOverlayColor = application("graphColorDefault")
			if comSexHtml = "M" then graphOverlayColor = application("graphColorOasiM")
			if comSexHtml = "F" then graphOverlayColor = application("graphColorOasiF")
		
		case "13AO"
			comGraphVersion = "Aspirational Organizational Inventory (A-OASI)"
			if showName then comGraphVersion = comfull_name & "<br>" & comGraphVersion
			graphOverlayColor = application("graphColorDefault")
			if comSexHtml = "M" then graphOverlayColor = application("graphColorOasiM")
			if comSexHtml = "F" then graphOverlayColor = application("graphColorOasiF")
			
		case "13EG"
			comGraphVersion = "Evaluation Group Composite graph (360&deg; ASI)"
			if comID = "" then comExtraWhereSql = " AND (lblVersion='13EM' OR lblVersion='13EF')" ' calculate composite
			graphOverlayColor = application("graphColor360")
			
		case "13AEG"
			comGraphVersion = "Aspirational Evaluation Group Composite graph (A-360&deg; ASI)"
			if comID = "" then comExtraWhereSql = " AND (lblVersion='13AEM' OR lblVersion='13AEF')" ' calculate composite
			graphOverlayColor = application("graphColor360")
			
		case "13EM"
			comGraphVersion = "Male Evaluation Composite graph (360&deg; ASI)"
			if comID = "" then
				comExtraWhereSql = " AND ((lblVersion='13EM' OR lblVersion='13EF') AND sex=1)" ' calculate composite
			else ' comID SET
				comGraphVersion = "Male Evaluation Inventory (360&deg; ASI)"
				if showName then comGraphVersion = comfull_name & "<br>" & comGraphVersion			
			end if
			graphOverlayColor = application("graphColor360M")
			
		case "13AEM"
			comGraphVersion = "Aspirational Male Evaluation Composite graph (A-360&deg; ASI)"
			if comID = "" then
				comExtraWhereSql = " AND ((lblVersion='13AEM' OR lblVersion='13AEF') AND sex=1)" ' calculate composite
			else ' comID SET
				comGraphVersion = "Male Evaluation Inventory (360&deg; ASI)"
				if showName then comGraphVersion = comfull_name & "<br>" & comGraphVersion			
			end if
			graphOverlayColor = application("graphColor360M")
			
		case "13EF"
			comGraphVersion = "Female Evaluation Composite graph (360&deg; ASI)"
			if comID = "" then
				comExtraWhereSql = " AND ((lblVersion='13EM' OR lblVersion='13EF') AND sex=2)" ' calculate composite
			else ' comID SET
				comGraphVersion = "Female Evaluation Inventory (360&deg; ASI)"
				if showName then comGraphVersion = comfull_name & "<br>" & comGraphVersion
			end if
			graphOverlayColor = application("graphColor360F")
			
		case "13AEF"
			comGraphVersion = "Aspirational Female Evaluation Composite graph (A-360&deg; ASI)"
			if comID = "" then
				comExtraWhereSql = " AND ((lblVersion='13AEM' OR lblVersion='13AEF') AND sex=2)" ' calculate composite
			else ' comID SET
				comGraphVersion = "Female Evaluation Inventory (360&deg; ASI)"
				if showName then comGraphVersion = comfull_name & "<br>" & comGraphVersion
			end if
			graphOverlayColor = application("graphColor360F")
					
		case "13G"
			comGraphVersion = "Group Composite graph (ASI)"
			comExtraWhereSql = " AND lblVersion='13R'" ' calculate composite
			graphOverlayColor = application("graphColorAsiComp") ' graphColor = "cccccc"
					
		case "13AG"
			comGraphVersion = "Aspirational Group Composite graph (A-ASI)"
			comExtraWhereSql = " AND lblVersion='13AR'" ' calculate composite
			graphOverlayColor = application("graphColorAsiComp") ' graphColor = "cccccc"
		
		case "13M"
			comGraphVersion = "Male Composite graph (ASI)"
			comExtraWhereSql = " AND lblVersion='13R' AND sex=1" ' calculate composite
			graphOverlayColor = application("graphColorAsiComp")
			graphOverlayColor2 = application("graphColorAsiM")
			brushStyle2 = 4
		
		case "13AM"
			comGraphVersion = "Aspirational Male Composite graph (A-ASI)"
			comExtraWhereSql = " AND lblVersion='13AR' AND sex=1" ' calculate composite
			graphOverlayColor = application("graphColorAsiComp")
			graphOverlayColor2 = application("graphColorAsiM")
			brushStyle2 = 4
			
		case "13F"
			comGraphVersion = "Female Composite graph (ASI)"
			comExtraWhereSql = " AND lblVersion='13R' AND sex=2" ' calculate composite
			graphOverlayColor = application("graphColorAsiComp")
			graphOverlayColor2 = application("graphColorAsiF")
			brushStyle2 = 4
			
		case "13AF"
			comGraphVersion = "Aspirational Female Composite graph (A-ASI)"
			comExtraWhereSql = " AND lblVersion='13AR' AND sex=2" ' calculate composite
			graphOverlayColor = application("graphColorAsiComp")
			graphOverlayColor2 = application("graphColorAsiF")
			brushStyle2 = 4
	
		case "13GO"
			comGraphVersion = "Group Composite graph (OASI)"
			comExtraWhereSql = " AND lblVersion='13O'" ' calculate composite
			graphOverlayColor = application("graphColorOasiComp")
	
		case "13AGO"
			comGraphVersion = "Aspirational Group Composite graph (A-OASI)"
			comExtraWhereSql = " AND lblVersion='13AO'" ' calculate composite
			graphOverlayColor = application("graphColorOasiComp")
			
		case "13MO"
			comGraphVersion = "Male Composite graph (OASI)"
			comExtraWhereSql = " AND lblVersion='13O' AND sex=1" ' calculate composite
			graphOverlayColor = application("graphColorOasiComp")
			graphOverlayColor2 = application("graphColorAsiM")
			brushStyle2 = 4
			
		case "13AMO"
			comGraphVersion = "Aspirational Male Composite graph (A-OASI)"
			comExtraWhereSql = " AND lblVersion='13AO' AND sex=1" ' calculate composite
			graphOverlayColor = application("graphColorOasiComp")
			graphOverlayColor2 = application("graphColorAsiM")
			brushStyle2 = 4
			
		case "13FO"
			comGraphVersion = "Female Composite graph (OASI)"
			comExtraWhereSql = " AND lblVersion='13O' AND sex=2" ' calculate composite
			graphOverlayColor = application("graphColorOasiComp")
			graphOverlayColor2 = application("graphColorAsiF")
			brushStyle2 = 4
			
		case "13AFO"
			comGraphVersion = "Aspirational Female Composite graph (A-OASI)"
			comExtraWhereSql = " AND lblVersion='13AO' AND sex=2" ' calculate composite
			graphOverlayColor = application("graphColorOasiComp")
			graphOverlayColor2 = application("graphColorAsiF")
			brushStyle2 = 4
			
		case "13C"
			comGraphVersion = "Database Composite"
			if showName then comGraphVersion = "Database Composite ID# " & comID & " <br>" & comtitle
			graphOverlayColor = application("graphColorComposite")
				
		case "13A"
			comGraphVersion = "Situational Inventory (ASSET)"
			if showName then comGraphVersion = comfull_name & "<br>" & comGraphVersion
			graphOverlayColor = application("graphColorAsset")
				
		case "13TA"
			comGraphVersion = "Situational Inventory (Asset-T)"
			if showName then comGraphVersion = comfull_name & "<br>" & comGraphVersion
			graphOverlayColor = application("graphColorAsset")
				
		case "13PA"
			comGraphVersion = "Situational Inventory (Asset-P)"
			if showName then comGraphVersion = comfull_name & "<br>" & comGraphVersion
			graphOverlayColor = application("graphColorAsset")
			
		case else
			 call noRecords(0) ' invalid comLblVersion
			 
	end select
	if not isNull(cpGraphColor) and cpGraphColor <> "" then graphColor=cpGraphColor
	if not isNull(cpGraphOverlayColor) and cpGraphOverlayColor <> "" then graphOverlayColor=cpGraphOverlayColor
	
'	+++++	Calculate group composite and populate scores(,) array
	if ID = "" then ' 13EG,13EM,13EF,13G,13M,13F,13GO,13MO,13FO (special case 13MF & 13MFO)
		select case lblVersion
			case "13EG","13EM","13EF","13G","13M","13F","13GO","13MO","13FO" , "13AEG","13AEM","13AEF","13AG","13AM","13AF","13AGO","13AMO","13AFO"
			
				subSql = getCompositeSql(extraWhereSql,groupCode) ' display_style_scores
						
				rCount = 0
				genderM = 0
				genderF = 0
				genderU = 0
				rsDB.Open subSql,instConn,1,1
				if rsDB.BOF and rsDB.EOF then ' no record found
					rsDB.Close
					call noRecords(12)
				end if
		
				rCount = rsDB("rCount") ' count(demog.ID) AS rCount
				genderM = rsDB("genderM") ' male gender count
				genderF = rsDB("genderF") ' female gender count
				genderU = rsDB("genderU") ' unknown gender count

				call getScores()'../ssi/display_style_scores.asp
				if isNumeric(scores(1,0)) then scores(1,0) = formatNumber(scores(1,0),2) ' cMean
				
				avgAge = roundOne(rsDB("avgAge"))
				avgEdu = roundOne(rsDB("avgEdu"))
					
'				SDev = square root of[ (sum of Xsquared -((sum of X)*(sum of X)/N))/ (N-1)) ]
				showSD = true
				sdAge = roundOne(rsDB("sdAge"))
				sdEdu = roundOne(rsDB("sdEdu"))
					
		'		for c = 1 to 9 ' set 2nd number display to standard deviation scores
		'			scores(2,c) = "<font color='#996600'>(" & roundOne(rsDB("sdStyle" & c)) & ")"
		'		next
		'		scores(2,0) = "<font color='#996600'>(" & roundOne(rsDB("sdcMean")) & ")"

				rsDB.Close
			
			case else '	13R,13O,13A, or 13C
				showSD = false
				call noRecords(0) ' not valid
				
		end select	
	end if ' ID = "" 
	
	
'	+++++	Calculate group composite and populate scores(,) array
	if comID = "" then ' 13EG,13EM,13EF,13G,13M,13F,13GO,13MO,13FO (special case 13MF & 13MFO)
		select case comLblVersion
			case "13EG","13EM","13EF","13G","13M","13F","13GO","13MO","13FO" , "13AEG","13AEM","13AEF","13AG","13AM","13AF","13AGO","13AMO","13AFO"
			
				subSql = getCompositeSql(comExtraWhereSql,comGroupCode) ' display_style_scores
						
				comrCount = 0
				comGenderM = 0
				comGenderF = 0
				comGenderU = 0
				rsDB.Open subSql,instConn,1,1
				if rsDB.BOF and rsDB.EOF then ' no record found
					rsDB.Close
					call noRecords(12)
				end if
		
				comrCount = rsDB("rCount") ' count(demog.ID) AS rCount
				comGenderM = rsDB("genderM") ' male gender count
				comGenderF = rsDB("genderF") ' female gender count
				comGenderU = rsDB("genderU") ' unknown gender count

'				Use the scores array position for the standard deviation to display the overlay graph values
				for c = 1 to 9
					scores(2,c) = roundOne(rsDB("style" & c))
				next
				scores(2,0) = 0
				if isNumeric(rsDB("cMean")) then scores(2,0) = formatNumber(rsDB("cMean"),2) ' cMean
				
				comAvgAge = roundOne(rsDB("avgAge"))
				comAvgEdu = roundOne(rsDB("avgEdu"))
					
'				SDev = square root of[ (sum of Xsquared -((sum of X)*(sum of X)/N))/ (N-1)) ]
				showSD = true
				sdAge = roundOne(rsDB("sdAge"))
				sdEdu = roundOne(rsDB("sdEdu"))
					
			'	for c = 1 to 9 ' set 2nd number display to standard deviation scores
			'		scores(2,c) = "<font color='#996600'>(" & roundOne(rsDB("sdStyle" & c)) & ")"
			'	next
			'	scores(2,0) = "<font color='#996600'>(" & roundOne(rsDB("sdcMean")) & ")"

				rsDB.Close
			
			case else '	13R,13O,13A, or 13C
				showSD = false
				call noRecords(0) ' not valid
				
		end select	
	end if ' comID = ""
	
	set rsDB = nothing
	set rsDB2 = nothing
		
	graphTitle = graphVersion	
	select case lblVersion
		case "13R","13O","13A","13TA","13PA" , "13AR","13AO"
			graphTitle = graphVersion & " : Group " & groupCode & " : ID# " & ID
			
		case "13EG","13EM","13EF","13G","13M","13F","13GO","13MO","13FO" , "13AEG","13AEM","13AEF","13AG","13AM","13AF","13AGO","13AMO","13AFO"
			graphTitle = "Group " & groupCode & " " & graphVersion
	end select
	
	comGraphTitle = comGraphVersion
	select case comlblVersion
		case "13R","13O","13A","13TA","13PA" , "13AR","13AO"
			comGraphTitle = comGraphVersion & " : Group " & comgroupCode & " : ID# " & comID
		
		case "13EG","13EM","13EF","13G","13M","13F","13GO","13MO","13FO" , "13AEG","13AEM","13AEF","13AG","13AM","13AF","13AGO","13AMO","13AFO"
			comGraphTitle = "Group " & comgroupCode & " " & comGraphVersion
	end select
		
'	Response.Write("<br>graphColor=" & graphColor & " : graphColor2= " & graphColor2 )
'	Response.Write("<br>graphOverlayColor=" & graphOverlayColor & " : graphOverlayColor2= " & graphOverlayColor2 )
	if graphColor = graphOverlayColor AND graphColor2 = graphOverlayColor2 then
'	if lblVersion = comlblVersion then
'		Response.Write("<br>Do switch" )
		if graphOverlayColor <> "" and graphOverlayColor2 <> "" then ' two values avaiable, invert color/hatch color
			oldGraphOverlayColor = graphOverlayColor
			graphOverlayColor = graphOverlayColor2
			graphOverlayColor2 = oldGraphOverlayColor
		else ' solid color graph, add a second hatch
	'		if graphOverlayColor = graphOverlayColor2 or graphOverlayColor2 = "" or isNull(graphOverlayColor2) or graphOverlayColor = "" or isNull(graphOverlayColor) then
			graphOverlayColor2 = graphOverlayColor
			graphOverlayColor = "333333"'"ffffff"'
			brushStyle2 = 4 ' hatch
		'	graphColor2 = graphColor
		'	graphColor = "ffffff"'"333333"
		'	brushStyle = 4 ' hatch
	'		end if
		end if
'		Response.Write("<br>graphColor=" & graphColor & " : graphColor2= " & graphColor2 )
'		Response.Write("<br>graphOverlayColor=" & graphOverlayColor & " : graphOverlayColor2= " & graphOverlayColor2 )
	
	end if
	
'	pageTitle = graphVersion & " / " & comGraphVersion
	pageTitle = graphTitle & " / " & comGraphTitle
	
'	Email report form fields
	formSubmitted = checkNull(Request.Form("formSubmitted"),"t/f") ' functions_formatting
	defaultSingleEmailSubject = replace("ASI: " & graphVersion & " : Group " & groupCode & " / " & comGraphVersion & " : Group " & comgroupCode ,"<br>"," ")'' " & groupCode & " activity status"' & application("domainName")
	singleEmailSubject = defaultSingleEmailSubject
	singleEmail = leaderEmail
	if formSubmitted then ' get form fields
		singleEmail = checkNull(Request.Form("singleEmail"),"memo")
		singleEmailSubject = checkNull(Request.Form("singleEmailSubject"),"memo")
		singleEmailBody = checkNull(Request.Form("singleEmailBody"),"memo")
		if isNull(singleEmailSubject) or singleEmailSubject = "" then singleEmailSubject = defaultSingleEmailSubject
		
		emailReport = checkNull(Request.Form("emailReport"),"t/f") ' functions_formatting
	end if ' emailReport

'	pageIconHtml = "<img src='" & getServerImageUrl() & "images/system/icon_system_" & frameName & ".gif' width='18' height='18' border='0'>"
%>
<html>
<head>
<title><%=application("baseTitle")%><%=pageTitle%></title>

<link rel="stylesheet" href="../styles.css" type="text/css">

<style>
	.editFormTextFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 19px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
	.editFormTextAreaFormat { background-color: #eeeeee; font-family: arial, helvetica; font-size: 12px; height: 60px; width: 320px; border: #6699CC; border-style: solid; border-top-width: 1px; border-right-width: 1px; border-bottom-width: 1px; border-left-width: 1px}
</style>
</head>

<body onLoad="<%=onLoadMenu%>" bgproperties="fixed" leftmargin="0" rightmargin="0" topmargin="0" bottommargin="0" marginheight="0" marginwidth="0">

<!--#include virtual='/ssi/banner_admin.asp'-->

<%
			if Request.QueryString("type") <> "print" then ' show options
'				Display 'printer friendly' link		
				Response.Write("<div align='center'><a target='_blank' href='" & frameName & ".asp?type=print&lbl=" & lblVersion & "&ID=" & ID & "&ng=" & newGroupCode & "&comlbl=" & comlblVersion & "&comID=" & comID & "&comng=" & comnewGroupCode & "&cpGraphColor=" & cpGraphColor & "&cpGraphOverlayColor=" & cpGraphOverlayColor & "'><img src='../images/system/icon_printer_friendly.png' border='0'></a></div>" & chr(10))
			end if
%>

<div align="center"><center>
<table border="0" cellpadding="0" cellspacing="0" width="<%=tableWidth%>">
  <tr>
	<td colspan="<%=colspan%>">
<%
'	+++++	Set up html block html
	reportPageTitle = "" ' not used	
	autoEmailSubject = defaultSingleEmailSubject ' application("companyInitials") & " group " & groupCode & " graph"
	completeReportPage = "" ' reset.  Will contain all report data in html form
	block1Data = "" ' graph image
	block2Data = "" ' scores info
	block3Data = "" ' graph info

'	++++++++++++++++++++++++++++++++++++++++
'	+++++	Create block1Data, graph image
'	Create graph and get graphName
	if PGRAPH=99 then
'		graphImgTag = createPolarGraphImgTagOvl(graphColor,graphOverlayColor,graphColor2,graphOverlayColor2,brushStyle,brushStyle2,"large","t")
'		ljust=""
'		for c=1 to 12
'			ljust = ljust & "&nbsp;"
'		next
'		response.write ljust & graphImgTag
		dim flip
		flip = Request.QueryString("flip")

		graphColor2=graphOverlayColor

		if flip <> "yes" then
			imagePath = createPolarGraphImgTagOvl(graphColor,graphOverlayColor,graphColor2,graphOverlayColor2,brushStyle,brushStyle2,"large","")
		else
			imagePath = createPolarGraphImgTagOvl(graphColor2,graphOverlayColor2,graphColor,graphOverlayColor,brushStyle,brushStyle2,"large","")
		end if


		newGraphURL=imagePath
		graphName="Graph Image"
		'newGraphURL = http://assess.connectiveleadership.com/_stage/results/graphs/asi_g_imih.gif
		'imagePath=D:\inetpub\ConnectiveLeadership\_stage\results\graphs\asi_g_imih.gif
		'graphName=asi_g_imih.gif


		if flip <> "yes" then

			legendUrl = "https://assess.connectiveleadership.com/tools/createPolarGraph.php?type=legend&color=" & graphColor & """"
			legendUrl2 = "https://assess.connectiveleadership.com/tools/createPolarGraph.php?type=legend&color=" & graphColor2 & """"

		else

			legendUrl = "https://assess.connectiveleadership.com/tools/createPolarGraph.php?type=legend&color=" & graphColor2 & """"
			legendUrl2 = "https://assess.connectiveleadership.com/tools/createPolarGraph.php?type=legend&color=" & graphColor & """"

		end if

		legendPath = legendUrl
		legendPath2 = legendUrl2
	else
		set Image = Server.CreateObject("AspImage.Image") ' Set Image here, not in function because the AspImage object can only be created once
		graphName = createGraph(graphColor,graphOverlayColor,graphColor2,graphOverlayColor2,brushStyle,brushStyle2,"large") ' ssi/graph.asp, draws and saves graph then returns the graph name
		set Image = nothing
'		graphName used by sendEmailImage() also

'		Add graph to html or embed for email
		newGraphUrl = imageUrl & "results/graphs/" & graphName
		imagePath = server.MapPath("/results/graphs") & "\" & graphName ' used in sendEmailImage
'		Response.Write ("<br>imagePath=" & imagePath)
	end if
	
	dim imageArray(2,1) ' image + 2 legend images
	imageArray(0,0) = imagePath
	imageArray(0,1) = graphName
		
	if PGRAPH=99 then
		block1Data = "<tr><td align='center'><img src='<!--replaceUrl-->' border='0'</td></tr>"
		block1Data = getBlockHtmlOpenTable(emailTableWidth,"") & block1Data & getBlockHtmlCloseTable()' & "&nbsp;"

		block1DataEmbed = replace(block1Data,"<!--replaceUrl-->",imagePathMed) ' Prepare graph to be embedded in an email
		block1Data = replace(block1Data,"<!--replaceUrl-->",newGraphUrl) ' prepare graph for html
	else
		block1Data = "<tr><td align='center'><img src='<!--replaceUrl-->' border='0'></td></tr>"
		block1Data = getBlockHtmlOpenTable(emailTableWidth,"") & block1Data & getBlockHtmlCloseTable()' & "&nbsp;"

		block1DataEmbed = replace(block1Data,"<!--replaceUrl-->",graphName) ' Prepare graph to be embedded in an email
		block1Data = replace(block1Data,"<!--replaceUrl-->",newGraphUrl) ' prepare graph for html
	end if
	
'	+++++	Create block2Data, scores info
	call sortScores() '../ssi/display_style_scores.asp
'	Adjust text for light grey done in ssi/graph_overlay.asp

	dim graphFontColor, graphFontOverlayColor
	if uCase(graphColor) = "FFFFFF" then
		graphFontColor = "CCCCCC" 'cannot see white
	else
		graphFontColor = graphColor
	end if
	if uCase(graphOverlayColor) = "FFFFFF" then
		graphFontOverlayColor = "CCCCCC" 'cannot see white
	else
		graphFontOverlayColor = graphOverlayColor
	end if
	for c = 0 to 9 ' set comparison scores to display in color2
	'	scores(2,c) = "&nbsp;/&nbsp;" & scores(2,c)
		scores(1,c) = "<font color='#" & graphFontColor & "'>" & scores(1,c) & "</font>" ' set first scores to display in color1
		scores(2,c) = "&nbsp;/&nbsp;<font color='#" & graphFontOverlayColor & "'>" & scores(2,c) & "</font>"' set comparison scores to display in color2
	next

	block2Data = displayScores(570) '../ssi/display_style_scores.asp
'	Response.Write(block2Data)

	dim colorGraph, colorOverlayGraph
	
	if flip <> "yes" then

		colorGraph = "<!--emr&nbsp;&nbsp;<b>Graph color:</b>&nbsp;"
		colorGraph = colorGraph & "<select name='graphColor' id='graphColor' class='editFormSelectFieldFormat'"
		if Request.QueryString("type") <> "print" then colorGraph=colorGraph & " onchange='changeGraphColor(this);'"
		colorGraph = colorGraph & ">"
		colorGraph = colorGraph & chr(10) & fnGraphColor() & "emr-->"

		colorOverlayGraph = "<!--emr&nbsp;&nbsp;<b>Overlay color:</b>&nbsp;"
		colorOverlayGraph = colorOverlayGraph & "<select name='graphOverlayColor' id='graphOverlayColor' class='editFormSelectFieldFormat'"
		if Request.QueryString("type") <> "print" then colorOverlayGraph=colorOverlayGraph & " onchange='changeGraphOverlayColor(this);'"
		colorOverlayGraph = colorOverlayGraph & ">"
		colorOverlayGraph = colorOverlayGraph & chr(10) & fnGraphColor() & "emr-->"

		flip = "yes"

	else

		colorGraph = "<!--emr&nbsp;&nbsp;<b>Graph color:</b>&nbsp;"
		colorGraph = colorGraph & "<select name='graphOverlayColor' id='graphOverlayColor' class='editFormSelectFieldFormat'"
		if Request.QueryString("type") <> "print" then colorGraph=colorGraph & " onchange='changeGraphColor(this);'"
		colorGraph = colorGraph & ">"
		colorGraph = colorGraph & chr(10) & fnGraphColor() & "emr-->"

		colorOverlayGraph = "<!--emr&nbsp;&nbsp;<b>Overlay color:</b>&nbsp;"
		colorOverlayGraph = colorOverlayGraph & "<select name='graphColor' id='graphColor' class='editFormSelectFieldFormat'"
		if Request.QueryString("type") <> "print" then colorOverlayGraph=colorOverlayGraph & " onchange='changeGraphOverlayColor(this);'"
		colorOverlayGraph = colorOverlayGraph & ">"
		colorOverlayGraph = colorOverlayGraph & chr(10) & fnGraphColor() & "emr-->"

		flip = "no"

	end if

	function recordInfo(lblVersion)
		select case lblVersion
		
			case "13R", "13O" , "13AR", "13AO"
				recordInfo = graphVersion
				'add fullname 01192020
				recordInfo = recordInfo & ": " & sexHtml & age & ": Edu:" & edu
				if not(session("adminAccess")) then
					if showName then recordInfo = recordInfo & ":&nbsp;ID# " & ID & "&nbsp;:&nbsp;Group " & groupCode & ":&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
				else
					recordInfo = recordInfo & " (" & full_name & ")"
					if showName then recordInfo = recordInfo & ":&nbsp;<!--emr<a href='../admin/inventory_display.asp?ID=" & ID & "' class='linkMed'>emr-->ID# " & ID & "<!--emr</a>emr-->&nbsp;:&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
				end if
				
			case "13EG", "13EM", "13EF" , "13AEG", "13AEM", "13AEF"
				recordInfo = graphVersion
				if not(session("adminAccess")) then
					if showName then recordInfo = recordInfo & ":&nbsp;Group " & groupCode & ":&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?lbl=" & lblVersion & "&ng=" & groupCode & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
				else
					if showName then recordInfo = recordInfo & ":&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>emr-->:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?lbl=" & lblVersion & "&ng=" & groupCode & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
				end if
				'recordInfo = recordInfo & "<br>" & rCount & " records are in this Evaluation composite."
		'cmnt		recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font><br>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font>"
				'recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "<br>Average Education:&nbsp;" & avgEdu
				recordInfo = recordInfo & "<br>"
				recordInfo = recordInfo & "<table>"
				recordInfo = recordInfo & "<tr><td width='400px'>" & rCount & " records are in this Evaluation composite.</td>"
				recordInfo = recordInfo & "<td>&nbsp;Male:</td><td align='right'>&nbsp;" & genderM & "</td></tr>"
				recordInfo = recordInfo & "<tr><td>Average Age:&nbsp;" & avgAge & "</td><td>&nbsp;Female:</td><td align='right'>&nbsp;" & genderF & "</td></tr>"
				recordInfo = recordInfo & "<tr><td>Average Education:&nbsp;" & avgEdu & "</td><td>&nbsp;Unknown:</td><td align='right'>&nbsp;" & genderU & "</td></tr>"
				recordInfo = recordInfo & "</table>"
				if ID <> "" then ' ID set
					recordInfo = graphVersion
					recordInfo = recordInfo & ": " & sexHtml & age & ": Edu:" & edu
				'	if showName then recordInfo = recordInfo & ":&nbsp;<!--emr<a href='../admin/inventory_display.asp?ID=" & ID & "' class='linkMed'>emr-->ID# " & ID & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>emr-->"
					if not(session("adminAccess")) then
						if showName then recordInfo = recordInfo & ":&nbsp;ID# " & ID & "&nbsp;:&nbsp;Group " & groupCode & ":&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
					else
						if showName then recordInfo = recordInfo & ":&nbsp;<!--emr<a href='../admin/inventory_display.asp?ID=" & ID & "' class='linkMed'>emr-->ID# " & ID & "<!--emr</a>emr-->&nbsp;:&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
					end if
				
				end if
				
			case "13A"
				recordInfo = graphVersion
				if not(session("adminAccess")) then
					if showName then recordInfo = recordInfo & ":&nbsp;ID# " & ID & "<!--emr</a>emr-->&nbsp;:&nbsp;Group " & groupCode & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
				else
					if showName then recordInfo = recordInfo & ":&nbsp;<!--emr<a href='../admin/asset_edit.asp?ID=" & ID & "' class='linkMed'>emr-->ID# " & ID & "<!--emr</a>emr-->&nbsp;:&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
				end if
				
			case "13TA"
				recordInfo = graphVersion
				if not(session("adminAccess")) then
					if showName then recordInfo = recordInfo & ":&nbsp;ID# " & ID & "<!--emr</a>emr-->&nbsp;:&nbsp;Group " & groupCode & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
				else
					if showName then recordInfo = recordInfo & ":&nbsp;<!--emr<a href='../admin/asset_edit.asp?ID=" & ID & "' class='linkMed'>emr-->ID# " & ID & "<!--emr</a>emr-->&nbsp;:&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
				end if
				
			case "13PA"
				recordInfo = graphVersion
				if not(session("adminAccess")) then
					if showName then recordInfo = recordInfo & ":&nbsp;ID# " & ID & "<!--emr</a>emr-->&nbsp;:&nbsp;Group " & groupCode & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
				else
					if showName then recordInfo = recordInfo & ":&nbsp;<!--emr<a href='../admin/asset_edit.asp?ID=" & ID & "' class='linkMed'>emr-->ID# " & ID & "<!--emr</a>emr-->&nbsp;:&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
				end if
			
			case "13C" ' database composite
				recordInfo = "Database Composite"
				if not(session("adminAccess")) then
					if showName then recordInfo = recordInfo & " ID# " & ID & "&nbsp;:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
				else
					if showName then recordInfo = recordInfo & " <!--emr<a href='../admin/composites_db_edit.asp?compositeID=" & ID & "' class='linkMed'>emr-->ID# " & ID & "<!--emr</a>emr-->&nbsp;:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & ID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
				end if
				'recordInfo = recordInfo & "<br>" & rCount & " records are in this composite."
				'recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font><br>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font>"
				recordInfo = recordInfo & "<br>"
				recordInfo = recordInfo & "<table>"
				recordInfo = recordInfo & "<tr><td width='400px'>" & rCount & " records are in this composite.</td>"
				recordInfo = recordInfo & "<td>&nbsp;Male:</td><td align='right'>&nbsp;" & genderM & "</td></tr>"
				recordInfo = recordInfo & "<tr><td>Average Age:&nbsp;" & avgAge & "&nbsp;<font color='#996600'>(" & sdAge & ")</font></td><td>&nbsp;Female:</td><td align='right'>&nbsp;" & genderF & "</td></tr>"
				recordInfo = recordInfo & "<tr><td>Average Education:&nbsp;" & avgEdu & "&nbsp;<font color='#996600'>(" & sdEdu & ")</font></td><td>&nbsp;Unknown:</td><td align='right'>&nbsp;" & genderU & "</td></tr>"
				recordInfo = recordInfo & "</table>"
				recordInfo = recordInfo & "<br>" & buildText
			
			case else ' 13G, 13GO, 13F, 13FO, 13M, 13MO
				recordInfo = graphVersion
				if not(session("adminAccess")) then
					if showName then recordInfo = recordInfo & ": Group " & groupCode & "<!--emr</a>emr-->:&nbsp;&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?lbl=" & lblVersion & "&ng=" & groupCode & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
				else
					if showName then recordInfo = recordInfo & ": <!--emr<a href='../admin/groups_display.asp?groupCode=" & groupCode & "' class='linkMed'>emr-->Group " & groupCode & "<!--emr</a>emr-->:&nbsp;&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?lbl=" & lblVersion & "&ng=" & groupCode & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorGraph
				end if
				'recordInfo = recordInfo & "<br>" & rCount & " records are in this group composite."
				'recordInfo = recordInfo & "<br>Average Age:&nbsp;" & avgAge & "<br>Average Education:&nbsp;" & avgEdu
				recordInfo = recordInfo & "<br>"
				recordInfo = recordInfo & "<table>"
				recordInfo = recordInfo & "<tr><td width='400px'>" & rCount & " records are in this group composite.</td>"
				recordInfo = recordInfo & "<td>&nbsp;Male:</td><td align='right'>&nbsp;" & genderM & "</td></tr>"
				recordInfo = recordInfo & "<tr><td>Average Age:&nbsp;" & avgAge & "</td><td>&nbsp;Female:</td><td align='right'>&nbsp;" & genderF & "</td></tr>"
				recordInfo = recordInfo & "<tr><td>Average Education:&nbsp;" & avgEdu & "</td><td>&nbsp;Unknown:</td><td align='right'>&nbsp;" & genderU & "</td></tr>"
				recordInfo = recordInfo & "</table>"
		
		end select
	end function
	
	function comRecordInfo(comlblVersion)
		select case comlblVersion
		
			case "13R", "13O" , "13AR", "13AO"
				comRecordInfo = comGraphVersion
				'add fullname 01192020
				comRecordInfo = comRecordInfo & ": " & comSexHtml & comAge & "--: Edu:" & comEdu & " (" & comFull_name & ")"
				if not(session("adminAccess")) then
					if showName then comRecordInfo = comRecordInfo & ":&nbsp;ID# " & comID & ":&nbsp;Group " & comgroupCode & "&nbsp;:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & comID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorOverlayGraph
				else
					if showName then comRecordInfo = comRecordInfo & ":&nbsp;<!--emr<a href='../admin/inventory_display.asp?ID=" & comID & "' class='linkMed'>emr-->ID# " & comID & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & comgroupCode & "' class='linkMed'>emr-->Group " & comgroupCode & "<!--emr</a>emr-->&nbsp;:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & comID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorOverlayGraph
				end if
			
			case "13EG", "13EM", "13EF"	, "13AEG", "13AEM", "13AEF"
				comRecordInfo = comGraphVersion
				if not(session("adminAccess")) then
					if showName then comRecordInfo = comRecordInfo & ":&nbsp;Group " & comgroupCode & ":&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?lbl=" & comlblVersion & "&ng=" & comGroupCode & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorOverlayGraph
				else
					if showName then comRecordInfo = comRecordInfo & ":&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & comgroupCode & "' class='linkMed'>emr-->Group " & comgroupCode & "<!--emr</a>emr-->:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?lbl=" & comlblVersion & "&ng=" & comGroupCode & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorOverlayGraph
				end if
				'comRecordInfo = comRecordInfo & "<br>" & comrCount & " records are in this evaluation composite."
		'cmnt		comRecordInfo = comRecordInfo & "<br>Average Age:&nbsp;" & comavgAge & "&nbsp;<font color='#996600'>(" & comsdAge & ")</font><br>Average Education:&nbsp;" & comAvgEdu & "&nbsp;<font color='#996600'>(" & comsdEdu & ")</font>"
				'comRecordInfo = comRecordInfo & "<br>Average Age:&nbsp;" & comavgAge & "<br>Average Education:&nbsp;" & comavgEdu
				comRecordInfo = comRecordInfo & "<br>"
				comRecordInfo = comRecordInfo & "<table>"
				comRecordInfo = comRecordInfo & "<tr><td width='400px'>" & comrCount & " records are in this evaluation composite.</td>"
				comRecordInfo = comRecordInfo & "<td>&nbsp;Male:</td><td align='right'>&nbsp;" & comGenderM & "</td></tr>"
				comRecordInfo = comRecordInfo & "<tr><td>Average Age:&nbsp;" & comavgAge & "</td><td>&nbsp;Female:</td><td align='right'>&nbsp;" & comGenderF & "</td></tr>"
				comRecordInfo = comRecordInfo & "<tr><td>Average Education:&nbsp;" & comavgEdu & "</td><td>&nbsp;Unknown:</td><td align='right'>&nbsp;" & comGenderU & "</td></tr>"
				comRecordInfo = comRecordInfo & "</table>"
				if comID <> "" then ' comID set
					comRecordInfo = comGraphVersion
					comRecordInfo = comRecordInfo & ": " & comSexHtml & comAge & ": Edu:" & comEdu
				'	if showName then comRecordInfo = comRecordInfo & ":&nbsp;<!--emr<a href='../admin/inventory_display.asp?ID=" & comID & "' class='linkMed'>emr-->ID# " & comID & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & comgroupCode & "' class='linkMed'>emr-->Group " & comgroupCode & "<!--emr</a>emr-->"
					if not(session("adminAccess")) then
						if showName then comRecordInfo = comRecordInfo & ":&nbsp;ID# " & comID & ":&nbsp;Group " & comgroupCode & "&nbsp;:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & comID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorOverlayGraph
					else
						if showName then comRecordInfo = comRecordInfo & ":&nbsp;<!--emr<a href='../admin/inventory_display.asp?ID=" & comID & "' class='linkMed'>emr-->ID# " & comID & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & comgroupCode & "' class='linkMed'>emr-->Group " & comgroupCode & "<!--emr</a>emr-->&nbsp;:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & comID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorOverlayGraph
					end if
			
				end if
				
			case "13A"
				comRecordInfo = comGraphVersion
				if not(session("adminAccess")) then
					if showName then comRecordInfo = comRecordInfo & ":&nbsp;ID# " & comID & ":&nbsp;Group " & comgroupCode & "&nbsp;:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & comID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorOverlayGraph
				else
					if showName then comRecordInfo = comRecordInfo & ":&nbsp;<!--emr<a href='../admin/asset_edit.asp?ID=" & comID & "' class='linkMed'>emr-->ID# " & comID & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & comgroupCode & "' class='linkMed'>emr-->Group " & comgroupCode & "<!--emr</a>emr-->&nbsp;:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & comID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorOverlayGraph
				end if
				
			case "13TA"
				comRecordInfo = comGraphVersion
				if not(session("adminAccess")) then
					if showName then comRecordInfo = comRecordInfo & ":&nbsp;ID# " & comID & ":&nbsp;Group " & comgroupCode & "&nbsp;:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & comID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorOverlayGraph
				else
					if showName then comRecordInfo = comRecordInfo & ":&nbsp;<!--emr<a href='../admin/asset_edit.asp?ID=" & comID & "' class='linkMed'>emr-->ID# " & comID & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & comgroupCode & "' class='linkMed'>emr-->Group " & comgroupCode & "<!--emr</a>emr-->&nbsp;:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & comID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorOverlayGraph
				end if
				
			case "13PA"
				comRecordInfo = comGraphVersion
				if not(session("adminAccess")) then
					if showName then comRecordInfo = comRecordInfo & ":&nbsp;ID# " & comID & ":&nbsp;Group " & comgroupCode & "&nbsp;:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & comID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorOverlayGraph
				else
					if showName then comRecordInfo = comRecordInfo & ":&nbsp;<!--emr<a href='../admin/asset_edit.asp?ID=" & comID & "' class='linkMed'>emr-->ID# " & comID & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & comgroupCode & "' class='linkMed'>emr-->Group " & comgroupCode & "<!--emr</a>emr-->&nbsp;:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & comID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorOverlayGraph
				end if
			
			case "13C" ' database composite
				comRecordInfo = "Database Composite"
				if not(session("adminAccess")) then
					if showName then comRecordInfo = comRecordInfo & " ID# " & comID & ":&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & comID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->&nbsp;" & colorOverlayGraph
				else
					if showName then comRecordInfo = comRecordInfo & " <!--emr<a href='../admin/composites_db_edit.asp?compositeID=" & comID & "' class='linkMed'>emr-->ID# " & comID & "<!--emr</a>emr--> :&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?ID=" & comID & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->&nbsp;" & colorOverlayGraph
				end if
				'comRecordInfo = comRecordInfo & "<br>" & comrCount & " records are in this composite."
				'comRecordInfo = comRecordInfo & "<br>Average Age:&nbsp;" & comavgAge & "&nbsp;<font color='#996600'>(" & comsdAge & ")</font><br>Average Education:&nbsp;" & comavgEdu & "&nbsp;<font color='#996600'>(" & comsdEdu & ")</font>"
				comRecordInfo = comRecordInfo & "<br>"
				comRecordInfo = comRecordInfo & "<table>"
				comRecordInfo = comRecordInfo & "<tr><td width='400px'>" & comrCount & " records are in this composite.</td>"
				comRecordInfo = comRecordInfo & "<td>&nbsp;Male:</td><td align='right'>&nbsp;" & comGenderM & "</td></tr>"
				comRecordInfo = comRecordInfo & "<tr><td>Average Age:&nbsp;" & comAvgAge & "&nbsp;<font color='#996600'>(" & comsdAge & ")</font></td><td>&nbsp;Female:</td><td align='right'>&nbsp;" & comGenderF & "</td></tr>"
				comRecordInfo = comRecordInfo & "<tr><td>Average Education:&nbsp;" & comavgEdu & "&nbsp;<font color='#996600'>(" & comsdEdu & ")</font></td><td>&nbsp;Unknown:</td><td align='right'>&nbsp;" & comGenderU & "</td></tr>"
				comRecordInfo = comRecordInfo & "</table>"
				comRecordInfo = comRecordInfo & "<br>" & comBuildText
			
			case else ' 13G, 13GO, 13F, 13FO, 13M, 13MO
				comRecordInfo = comGraphVersion
				if not(session("adminAccess")) then
					if showName then comRecordInfo = comRecordInfo & ":&nbsp;Group " & comgroupCode & ":&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?lbl=" & comlblVersion & "&ng=" & comGroupCode & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorOverlayGraph
				else
					if showName then comRecordInfo = comRecordInfo & ":&nbsp;<!--emr<a href='../admin/groups_display.asp?groupCode=" & comgroupCode & "' class='linkMed'>emr-->Group " & comgroupCode & "<!--emr</a>emr-->:&nbsp;<!--emr<a href='../" & application("graphFolder") & "/graph_setup.asp?lbl=" & comlblVersion & "&ng=" & comGroupCode & "&cpGraphColor=" & cpGraphColor & "' class='linkMed'>View graph</a>emr-->" & colorOverlayGraph
				end if
				'comRecordInfo = comRecordInfo & "<br>" & comrCount & " records are in this composite."
				'comRecordInfo = comRecordInfo & "<br>Average Age:&nbsp;" & comavgAge & "<br>Average Education:&nbsp;" & comavgEdu
				comRecordInfo = comRecordInfo & "<br>"
				comRecordInfo = comRecordInfo & "<table>"
				comRecordInfo = comRecordInfo & "<tr><td width='400px'>" & comrCount & " records are in this composite.</td>"
				comRecordInfo = comRecordInfo & "<td>&nbsp;Male:</td><td align='right'>&nbsp;" & comGenderM & "</td></tr>"
				comRecordInfo = comRecordInfo & "<tr><td>Average Age:&nbsp;" & comAvgAge & "</td><td>&nbsp;Female:</td><td align='right'>&nbsp;" & comGenderF & "</td></tr>"
				comRecordInfo = comRecordInfo & "<tr><td>Average Education:&nbsp;" & comavgEdu & "</td><td>&nbsp;Unknown:</td><td align='right'>&nbsp;" & comGenderU & "</td></tr>"
				comRecordInfo = comRecordInfo & "</table>"
		
		end select
	end function
	
'	+++++	Create block3Data, graph info
'	Adjust for email form and 'flip' link
	redirectGroupCode = newGroupCode
	comRedirectGroupCode = comNewGroupCode
	if ID <> "" then redirectGroupCode = ""
	if comID <> "" then comRedirectGroupCode = ""
	
	if PGRAPH=99 then
		'skip this update, already done
	else
		legendUrl = imageUrl & "results/graphs/legend_" & graphName
		legendUrl2 = imageUrl & "results/graphs/legend2_" & graphName
		legendPath = server.MapPath("/results/graphs") & "\legend_" & graphName
		legendPath2 = server.MapPath("/results/graphs") & "\legend2_" & graphName
	end if

'	Prepare images to embed in email
	imageArray(1,0) = legendPath
	imageArray(1,1) = "legend_" & graphName
	imageArray(2,0) = legendPath2
	imageArray(2,1) = "legend2_" & graphName
		
	if PGRAPH=99 then
		block3Data = "<tr><td colspan='2'>&nbsp;<br><b>Legend:</b><br><img src='" & getServerImageUrl() & "images/spacer_h1.gif' width='" & emailTableWidth & "' height='2'></td></tr>" & chr(10)
		block3Data = block3Data & "<tr>"
		block3Data = block3Data & "  <td width='70'><img src='<!--replaceUrl-->' border='0' class='imageStyle1'>&nbsp;</td>"
		'add name to Legend 01192020
		block3Data = block3Data & "  <td valign='middle'>Record 1:&nbsp;" & recordInfo(lblVersion) & "</td></tr>"
		block3Data = block3Data & "<tr><td colspan='2' style='text-align:center;height:12px;'><img src='" & getServerImageUrl() & "images/spacer_h1.gif' width='" & emailTableWidth & "' height='2'></td></tr>" & chr(10)
		block3Data = block3Data & "<tr>"
		block3Data = block3Data & "  <td width='70'><img src='<!--replaceUrl2-->' border='0' class='imageStyle1'>&nbsp;</td>"
		block3Data = block3Data & "  <td valign='middle'>Record 2:&nbsp;" & comRecordInfo(comlblVersion) & "</td></tr>"
		block3Data = getBlockHtmlOpenTable(emailTableWidth,"") & block3Data & getBlockHtmlCloseTable()' & "&nbsp;"

		block3DataEmbed = replace(block3Data,"<!--replaceUrl-->","legend_" & graphName) ' Prepare graph to be embedded in an email
		block3DataEmbed = replace(block3DataEmbed,"<!--replaceUrl2-->","legend2_" & graphName) ' Prepare graph to be embedded in an email
		block3Data = replace(block3Data,"<!--replaceUrl-->",legendUrl) ' prepare graph for html
		block3Data = replace(block3Data,"<!--replaceUrl2-->",legendUrl2) ' prepare graph for html
	else
		block3Data = "<tr><td colspan='2'>&nbsp;<br><b>Legend:</b><br><img src='" & getServerImageUrl() & "images/spacer_h1.gif' width='" & emailTableWidth & "' height='2'></td></tr>" & chr(10)
		block3Data = block3Data & "<tr>"
		block3Data = block3Data & "  <td width='70'><img src='<!--replaceUrl-->' border='0' class='imageStyle1'>&nbsp;</td>"
		block3Data = block3Data & "  <td valign='middle'>Record 1:&nbsp;" & recordInfo(lblVersion) & "</td></tr>"
		block3Data = block3Data & "<tr><td colspan='2' style='text-align:center;height:12px;'><img src='" & getServerImageUrl() & "images/spacer_h1.gif' width='" & emailTableWidth & "' height='2'></td></tr>" & chr(10)
		block3Data = block3Data & "<tr>"
		block3Data = block3Data & "  <td width='70'><img src='<!--replaceUrl2-->' border='0' class='imageStyle1'>&nbsp;</td>"
		block3Data = block3Data & "  <td valign='middle'>Record 2:&nbsp;" & comRecordInfo(comlblVersion) & "</td></tr>"
		block3Data = getBlockHtmlOpenTable(emailTableWidth,"") & block3Data & getBlockHtmlCloseTable()' & "&nbsp;"

		block3DataEmbed = replace(block3Data,"<!--replaceUrl-->","legend_" & graphName) ' Prepare graph to be embedded in an email
		block3DataEmbed = replace(block3DataEmbed,"<!--replaceUrl2-->","legend2_" & graphName) ' Prepare graph to be embedded in an email
		block3Data = replace(block3Data,"<!--replaceUrl-->",legendUrl) ' prepare graph for html
		block3Data = replace(block3Data,"<!--replaceUrl2-->",legendUrl2) ' prepare graph for html
	end if
		
'	+++++++++++++++++++++++++++++++++++++++
'	+++++	Create report options form html for admin page
	reportFormOpenHtml =					  "<form method='post' action='" & frameName & ".asp?ID=" & ID & "&ng=" & redirectGroupCode & "&lbl=" & lblVersion & "&comID=" & comID & "&comng=" & comRedirectGroupCode & "&comlbl=" & comLblVersion & "&cpGraphColor=" & cpGraphColor & "&cpGraphOverlayColor=" & cpGraphOverlayColor & "' name='reportForm' id='reportForm'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='formSubmitted' value='true'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='emailReport' value='false'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='cpGraphColor' value='" & cpGraphColor & "'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='cpGraphOverlayColor' value='" & cpGraphOverlayColor & "'>" & chr(10)
	reportFormOpenHtml = reportFormOpenHtml & "<input type='hidden' name='cpColorChange' value='0'>" & chr(10)
	reportFormCloseHtml = "</form>" & chr(10)

'	+++++	Create email report to an address form html for admin page
	emailFormHtml = makeEmailFormHtml(ID,frameName,emailColSpan,singleEmail,singleEmailSubject,singleEmailBody) ' functions_formatting

'	+++++++++++++++++++++++++++++
'	+++++	Create html for all pages
'	completeReportPage = block1Data & block2Data & block3Data' & block4Data & block5Data & block6Data
'	completeReportPageEmbed = block1DataEmbed & block2Data & block3DataEmbed' & block4Data & block5Data & block6Data
	completeReportPage = block1Data & block2Data & block3Data' & block4Data & block5Data & block6Data
	completeReportPageEmbed = completeReportPage  'block1DataEmbed & block2Data & block3DataEmbed' & block4Data & block5Data & block6Data
	completeReportPage = replace(completeReportPage,"<!--emr","")  'block1DataEmbed & block2Data & block3DataEmbed' & block4Data & block5Data & block6Data
	completeReportPage = replace(completeReportPage,"emr-->","")  'block1DataEmbed & block2Data & block3DataEmbed' & block4Data & block5Data & block6Data
	
	if emailReport then ' email report to a single email address
		if not isNull(parseEmail(singleEmail)) then	' valid email address ' ssi/functions_formatting		
			if isNull(singleEmailSubject) then singleEmailSubject = defaultSingleEmailSubject

			singleEmailBodyHtml =						"<tr>" & chr(10)
		'	singleEmailBodyHtml = singleEmailBodyHtml & "  <td colspan='" & emailColSpan & "'>&nbsp;<br>" & parseCR(singleEmailBody) & "<br>&nbsp;</td>" & chr(10)
			singleEmailBodyHtml = singleEmailBodyHtml & "  <td colspan='" & emailColSpan & "'>" & parseCR(singleEmailBody) & "</td>" & chr(10)
			singleEmailBodyHtml = singleEmailBodyHtml & "</tr>" & chr(10)
			if isNull(singleEmailBody) then singleEmailBodyHtml = ""

'			+++++	Assemble page to email
			htmlEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & singleEmailBodyHtml & getBlockHtmlCloseTable() & completeReportPage & getBlockHtmlFooter()
			htmlEmailMessageEmbed = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & getBlockHtmlOpenTable(emailTableWidth,"fontMed") & singleEmailBodyHtml & getBlockHtmlCloseTable() & completeReportPageEmbed & getBlockHtmlFooter()

'			Response.Write ( htmlEmailMessage )
		
'			+++++	Email report to single email address
			if sendEmailImage(imageArray,singleEmail, Application("mainEmail"),singleEmailSubject,htmlEmailMessageEmbed,0) then msgCode = 2 ' report emailed ' ssi/functions_formatting
'			+++++	Email copy of report to the site admin
'			if sendEmailImage(imageArray,application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessageEmbed,0) and msgCode <> 2 then msgCode = 3 ' ssi/functions_formatting
'			call sendEmailImage(imageArray,application("mainEmail"), makeValidEmail(singleEmail),singleEmailSubject,htmlEmailMessageEmbed,0) ' ssi/functions_formatting

			else
				msgCode = 1 ' not valid email address
		end if
	end if

'	+++++	Prepare status messages
	select case msgCode
		case "1"
			msgText = "Please enter a valid email address to send this overlay graph to.<br>&nbsp;"
		case "2"
			msgText = "The overlay graph has been emailed to " & singleEmail & " <font color='#009900'>successfully</font>.<br>&nbsp;"
		case "3"
			msgText = "The overlay graph has been emailed to " & application("adminEmail") & " <font color='#009900'>successfully</font>.<br>&nbsp;"
		case else
			msgText = ""
	end select

'	+++++	Display message text if needed
	if msgText <> "" then
		Response.Write("</td></tr>")
		call displayMsg(msgText) ' functions_extras
		Response.Write("<tr><td colspan='" & colSpan & "' align='center'>" & chr(10))
	end if
	
	set rsDB = Nothing
	
	if autoCreate then ' do automated task 
'		+++++	Assemble page to email
		autoEmailMessage = getBlockHtmlHead() & getBlockHtmlBanner() & reportPageTitle & completeReportPageEmbed & getBlockHtmlFooter()
'		Response.Write ( autoEmailMessage )

'		+++++	Email copy of overlay graph to the site admin
	'	call sendEmail(application("adminEmail"), makeValidEmail(singleEmail),singleEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		call sendEmail(application("mainEmail"), makeValidEmail(singleEmail),singleEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
'		call sendEmail("hfraschetti@earthlink.net", Application("adminEmail"),autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting

		if task = "current" then ' leader requested single email
'			+++++	Email overlay graph to single email address
			msgCode = 1
			if not isNull(parseEmail(leaderEmail)) then
				if sendEmail(leaderEmail, Application("mainEmail"),singleEmailSubject,autoEmailMessage,0) then msgCode = 2 ' overlay graph emailed ' ssi/functions_formatting
	
				call sendEmail(application("adminEmail"), leaderEmail,autoEmailSubject,autoEmailMessage,0) ' ssi/functions_formatting
				if msgCode = 2 then Response.Redirect("group_menu.asp?msgCode=1")
			end if
		end if
		
		Response.Write("Group " & groupCode & " summary overlay graph created") ' scheduled task run response message

		else ' display page in browser with extra overlay graph options 
			Response.Write(reportPageTitle & completeReportPage & getBlockCrLfHtml(colSpan))
		
			if Request.QueryString("type") <> "print" then ' show options

'				Display 'Flip the graph order' link
				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & "<tr><td>&nbsp;&nbsp;<a href='?comID=" & ID & "&ID=" & comID & "&ng=" & comRedirectGroupCode & "&comng=" & redirectGroupCode & "&lbl=" & comLblVersion & "&comlbl=" & lblVersion & "&cpGraphOverlayColor=" & cpGraphColor & "&cpGraphColor=" & cpGraphOverlayColor & "&flip=" & flip & "' class='linkMed'><img src='../images/nav_dot.gif' width='10' height='18' border='0'>&nbsp;Flip the graph order</a><br>&nbsp;</td></tr>" & getBlockHtmlCloseTable())

				if Request.QueryString("navForm") = "yes" then

					dim flipURL
					flipURL = "?comID=" & ID & "&ID=" & comID & "&ng=" & comRedirectGroupCode & "&comng=" & redirectGroupCode & "&lbl=" & comLblVersion & "&comlbl=" & lblVersion & "&cpGraphOverlayColor=" & cpGraphColor & "&cpGraphColor=" & cpGraphOverlayColor & "&flip=no"
					Response.Redirect(flipURL)

				end if



				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed"))
'				Display 'View narrative text results' record 1 link
'				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & "<tr><td><a href='../instruments/results.asp" & printLinkUrl & "' class='linkMed'><img src='../images/system/icon_print.gif' width='18' height='18' border='0'>&nbsp;Click here to view the graph and narrative text results record #1</a></td></tr>") ' & getBlockHtmlCloseTable()
'				if lblVersion <> "13EG" and lblVersion <> "13EM" and lblVersion <> "13EF" then Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & "<tr><td><a href='../instruments/results.asp" & printLinkUrl & "' class='linkMed'><img src='../images/system/icon_print.gif' width='18' height='18' border='0'>&nbsp;Click here to view the graph and narrative text results record #1</a></td></tr>") ' & getBlockHtmlCloseTable()
				if lblVersion <> "13EG" and lblVersion <> "13EM" and lblVersion <> "13EF" then Response.Write("<tr><td><a href='../instruments/results.asp" & printLinkUrl & "' class='linkMed'><img src='../images/system/icon_print.gif' width='18' height='18' border='0'>&nbsp;Click here to view the graph and narrative text results record #1</a></td></tr>") ' & getBlockHtmlCloseTable()
				
'				Display 'View narrative text results' record 2 link
'				Response.Write("<tr><td><a href='../instruments/results.asp" & printLinkUrl2 & "' class='linkMed'><img src='../images/system/icon_print.gif' width='18' height='18' border='0'>&nbsp;Click here to view the graph and narrative text results for record #2</a><br>&nbsp;</td></tr>" & getBlockHtmlCloseTable())
				if comLblVersion <> "13EG" and comLblVersion <> "13EM" and comLblVersion <> "13EF" then Response.Write("<tr><td><a href='../instruments/results.asp" & printLinkUrl2 & "' class='linkMed'><img src='../images/system/icon_print.gif' width='18' height='18' border='0'>&nbsp;Click here to view the graph and narrative text results for record #2</a><br>&nbsp;</td></tr>")
				
				Response.Write(getBlockHtmlCloseTable())
				
'				Display 'email page' links and info
				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed") & reportFormOpenHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())

'				Display 'printer friendly' link		
				Response.Write("<div align='center'><a target='_blank' href='" & frameName & ".asp?type=print&lbl=" & lblVersion & "&ID=" & ID & "&ng=" & newGroupCode & "&comlbl=" & comlblVersion & "&comID=" & comID & "&comng=" & comnewGroupCode & "&cpGraphColor=" & cpGraphColor & "&cpGraphOverlayColor=" & cpGraphOverlayColor & "'><img src='../images/system/icon_printer_friendly.png' border='0'></a></div>" & chr(10))
			end if
					
'			if Request.QueryString("type") <> "print" then ' display 'printer friendly' link
'				Response.Write(getBlockHtmlOpenTable(emailTableWidth,"fontMed"))
%><!--
				<tr><td colspan="<%=colspan%>">&nbsp;&nbsp;<a href="?comID=<%=ID%>&amp;ID=<%=comID%>&amp;ng=<%=comRedirectGroupCode%>&amp;comng=<%=redirectGroupCode%>&amp;lbl=<%=comLblVersion%>&amp;comlbl=<%=lblVersion%>" class="linkMed"><img src="../images/nav_dot.gif" width="10" height="18" border="0">&nbsp;Flip the graph order</a><br>&nbsp;</td></tr>
				
<%
		'		Response.Write(reportFormOpenHtml & emailFormHtml & reportFormCloseHtml & getBlockHtmlCloseTable())
%>
		
			<tr><td colspan="<%=colspan%>">
				<div align="center"><a href="<%=frameName%>.asp?type=print&amp;lbl=<%=lblVersion%>&amp;ID=<%=ID%>&amp;ng=<%=newGroupCode%>&amp;comlbl=<%=comlblVersion%>&amp;comID=<%=comID%>&amp;comng=<%=comnewGroupCode%>&amp;cpGraphColor=<%=cpGraphColor%>&amp;cpGraphOverlayColor=<%=cpGraphOverlayColor%>"><img src="../images/system/icon_printer_friendly.gif" border="0"></a></div>
--><%
'			end if	
	end if
%>
	</td>
  </tr>	
</table>
</center></div>
<script language="JavaScript">
<!--
	var form = document.reportForm;

	function changeGraphOverlayColor(obj) {
		if (form.cpGraphOverlayColor) {
			form.cpGraphOverlayColor.value = obj.value;
			form.cpColorChange.value = '1';
			form.submit();
		}
	} //changeGraphOverlayColor
	
	function changeGraphColor (obj) {
		if (form.cpGraphColor) {
			form.cpGraphColor.value = obj.value;
			form.cpColorChange.value = '1';
			form.submit();
		}
	} //changeGraphColor

	if (document.getElementById('graphColor')) document.getElementById('graphColor').value="<%=cpGraphColor%>";
	if (document.getElementById('graphOverlayColor')) document.getElementById('graphOverlayColor').value="<%=cpGraphOverlayColor%>";
//-->
</script>

<!--#include virtual='/ssi/footer_admin.asp'-->

</body>
</html>
