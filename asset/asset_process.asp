<!--#include virtual='/ssi/tempInstrumentsTblMgt.asp'-->

<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com
	
	Response.Buffer = true

	dim p_uid
	p_uid=""
	if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
		p_uid=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
	else
		Response.Redirect("inventory_iderr.asp")
	end if

	if not session("assetAllowed") and not session("assetTaskAllowed") and not session("assetPosAllowed") then Response.Redirect("../instruments/login_inventory.asp?task=logout")

%>

<!--#include virtual='/ssi/asset_data.asp'-->

<%
	dim section
	section = Request.QueryString("section")
	call saveTmpInstrumentsData() 'save the session variables
	if section = "" or isNull(section) then Response.Redirect("asset.asp?error=noSection")
	if section < 1 or section > 6 then Response.Redirect("asset.asp?error=badSection")
	section = int(section)

'	ssi/asset_data.asp sets : dim qText(93) , dim qGroup(6) , dim qGroupType(6)
	dim assetType
	assetType = "v1"
	if session("assetAllowed") then assetType = "v1"
	if session("assetTaskAllowed") then assetType = "v2Task"
	if session("assetPosAllowed") then assetType = "v2Pos"
	dim qGroup()
	select case assetType
		case "v1"
			Redim qGroup(UBound(qGroupv1))
			For iCtr = 0 TO UBound(qGroupv1)
				qGroup(iCtr) = qGroupv1(iCtr)
			Next		
		case "v2Task"
			Redim qGroup(UBound(qGroupv2Task))
			For iCtr = 0 TO UBound(qGroupv2Task)
				qGroup(iCtr) = qGroupv2Task(iCtr)
			Next		
		case "v2Pos"
			Redim qGroup(UBound(qGroupv2Pos))
			For iCtr = 0 TO UBound(qGroupv2Pos)
				qGroup(iCtr) = qGroupv2Pos(iCtr)
			Next		
	end Select

	dataString = ""
	for qNum = qGroup(section-1) to qGroup(section)' block of questions
		answer = Request.Form("q" & qNum)
		select case answer
			case "true"
				dataString = dataString & "T"
			case "false"
				dataString = dataString & "F"
			case "skip"
				dataString = dataString & "S"
			case "none"
				call saveTmpInstrumentsData() 'save the session variables
				Response.Redirect("asset_process.asp?error=miss&section=" & section)
		end select
	next
	
	Session("asset" & section) = dataString
	call saveTmpInstrumentsData() 'save the session variables				

	section = section + 1
	
	if section = 7 then Response.Redirect("asset_finish.asp")
	
	Response.Redirect("asset_content.asp?section=" & section)	
	
%>
