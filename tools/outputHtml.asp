<%
'this script takes the Assessment and saves it as an HTML file on the server

response.buffer = true
'on error resume next

	PGRAPH = Request.QueryString("PGRAPH") '99=From PHP -> createPolarGraph.PHP
	PGRAPH = 99 'JWTEMP

	passLevel = Request.QueryString("passLevel") ' ASI - used for re-direct
	task = Request.QueryString("task")
	if Request.Form("task") <> "" then task = Request.Form("task")
	lblVersion = Request.QueryString("lbl")

	lastName = session("invLastName")
	ID = session("asiID")
	
	compResults = false ' default setting to display ASI or OASI results
	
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