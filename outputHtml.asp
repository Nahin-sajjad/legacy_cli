<%
'this script takes the Assessment and saves it as an HTML file on the server

response.buffer = true
'on error resume next

	if (not isNull(session("resultsAccess")) and session("resultsAccess") = true and not isNull(session("asiID")) and session("asiID") <> "" and not isNull(session("invLastName")) and session("invLastName") <> "") or validateAccess(ID) then
		'good login
	else
		'before erroring, check if coming from Certified Practitioner
		if not session("memberAccess") and not session("passAccess") then
			Response.Redirect("inventory_iderr.asp")
		else
			'example link from CP: /instruments/results.asp?passLevel=results&view=true&ID=33416&lastName=Nafus
			session("asiID") = Request.QueryString("ID")
			session("invLastName") = Request.QueryString("lastName")
		end if
	end if
	PGRAPH = Request.QueryString("PGRAPH") '99=From PHP -> createPolarGraph.PHP
	PGRAPH = 99 'JWTEMP

	passLevel = Request.QueryString("passLevel") ' ASI - used for re-direct
	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")
	lblVersion = Request.QueryString("lbl")

	lastName = session("invLastName")
	ID = session("asiID")
	
	compResults = false ' default setting to display ASI or OASI results
	
	if Request.QueryString("view") = "true" then
		lastName = replace(Request.QueryString("lastName"),"_"," ")
		ID = Request.QueryString("ID")
		
		if ID = "0" then ' look for a group composite results setup info
			groupCode = Request.QueryString("gc")
			lblVersion = Request.QueryString("lbl")
			if (isNumeric(groupCode) and groupCode <> "" ) and lblVersion <> "" then
'				if left(lblVersion) = "13" then lblVersion = mid(lblVersion,3)
				lastName = ""				
				compResults = true
			end if
			
			if not compResults then Response.Redirect("../messages.asp?msgCode=4") ' &task=logout ' No valid records

		end if		
	end if
	lastNameSQ=replace(lastName,"%27","'") 'handle escaped URL single quotes
	
	if ID = "" or not isNumeric(ID) then Response.Redirect("login_inventory.asp?passLevel=results&task=logout")
	ID = cLng(ID)

function WriteToFile(FileName, Contents, Append)
	'on error resume next

	if Append = true then
	   iMode = 8
	else
	   iMode = 2
	end if

	set oFs = server.createobject("Scripting.FileSystemObject")
	set oTextFile = oFs.OpenTextFile(FileName, iMode, True)
	oTextFile.Write Contents
	oTextFile.Close
	set oTextFile = nothing
	set oFS = nothing

end function


URLtoFetch = "https://assess.connectiveleadership.com/instruments/results.asp?type=print&passLevel=results&view=true&lastName=Chiarchiaro&ID=34731"
OutputFile = Server.MapPath("\") & "\dompdf\output.html"

set httpRequest = CreateObject("WinHttp.WinHttprequest.5.1")
httpRequest.Open "GET", CStr(URLtoFetch)
httpRequest.setRequestHeader "Content-Type", "application/x-www-form-urlencoded"
httpRequest.send
strResponse = httpRequest.responseText

WriteToFile OutputFile, strResponse,false
%>