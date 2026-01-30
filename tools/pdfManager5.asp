	<!--#include virtual='/ssi/dbconn.asp'-->
	<!--#include virtual='/ssi/functions_formatting.asp'-->
	<!--#include virtual='/ssi/functions_record_display.asp'-->
	<!--#include virtual='/ssi/display_style_scores.asp'-->
	<!--#include virtual='/ssi/functions_extras.asp'-->
	<!--#include virtual='/ssi/asi_record_display.asp'-->

<%
Session.CodePage = 65001
groupCode = Request.QueryString("gc")
'timeStamp = Request.QueryString("timeStamp")
routineState = CInt(Request.QueryString("routineState"))
ID = Request.QueryString("ID")
lastName = Request.QueryString("lastName")
lbl = Request.QueryString("lbl")
pdfJob = Request.QueryString("pdfJob")
currentJob = Request.QueryString("currentJob")
batchTotal = Request.QueryString("batchTotal")
pdfToken = Request.QueryString("pdfToken")


totalPdfsCookie = Request.Cookies("totalPdfs" & pdfToken)
response.write("totalPdfsCookie: " & totalPdfsCookie)
if routineState <> 0 then totalPdfsCookie = cInt(totalPdfsCookie)

Dim destinationURL

function createFirstOrSinglePdf(totalPdfs, lastName, ID, lbl, gc, pdfJob, currentJob, pdfToken)

	Response.Cookies("totalPdfs" & pdfToken)=totalPdfs 'Set cookie with total number of records
	'Response.Cookies("routineState" & pdfToken) = 0 ' Set first "progress" cookie starting at 0%

	destinationURL = "../instruments/generateHTML3.asp?"
	destinationURL = destinationURL &  "lastName=" & lastName & "&"
	destinationURL = destinationURL &  "ID=" & ID & "&"
	destinationURL = destinationURL &  "lbl=" & lbl & "&"
	'destinationURL = destinationURL &  "timeStamp=" & timeStamp & "&"
	destinationURL = destinationURL &  "gc=" & gc & "&"
	destinationURL = destinationURL &  "pdfJob=" & pdfJob & "&"
	destinationURL = destinationURL &  "currentJob=" & currentJob & "&"
	destinationURL = destinationURL &  "batchTotal=" & totalPdfs & "&"
	destinationURL = destinationURL &  "pdfToken=" & pdfToken

end function

set rsDB = Server.CreateObject("ADODB.RecordSet")

response.write("<br>routineState GET: " & routineState)

if (routineState = 0 AND pdfJob <> "batchZipped") then
	if (pdfJob = "batch") then
		' Get user data and store to array
		selectSQL = "SELECT contact.lblVersion, contact.ID, contact.personalPrivacy, contact.activeRecord, contact.firstName, contact.lastName "
		fromSQL = "FROM instruments.contact "
		whereSQL = "WHERE contact.groupCode=" & groupCode & " AND (contact.lblVersion = '13R' OR contact.lblVersion = '13AR' OR contact.lblVersion = '13O' OR contact.lblVersion = '13AO' OR contact.lblVersion = '13R' OR contact.lblVersion = '13AEF' OR contact.lblVersion = '13EF' OR contact.lblVersion = '13AEM' OR contact.lblVersion = '13EM') AND lastName IS NOT NULL AND activeRecord=1 AND personalPrivacy<>1"
		SQL = selectSQL & fromSQL & whereSQL & orderBy
		Dim pdfArray()
		rsDB.Open SQL, instConn, 0,1
			Dim i
			i = 0
			while not rsDB.eof
				ReDim Preserve pdfArray(2,i)
				pdfArray(0,i) = rsDB("lastName")

				Dim strSearchString, strSearchFor
				strSearchString = pdfArray(0,i)
				strSearchFor = "&#39;"
				If InStr(1, strSearchString, strSearchFor) > 0 then pdfArray(0,i) = Replace(pdfArray(0,i), "&#39;", "'")
				response.write("<br>" & pdfArray(0,i))
				'response.end
				pdfArray(1,i) = rsDB("ID")
				pdfArray(2,i) = rsDB("lblversion")

				rsDB.MoveNext
				i = i + 1
			wend
		rsDB.Close

		' Store array and total number of PDFs in session variables
		Dim pdfArray2, pdfToken
		'pdfToken = generateRandomString(32, 32)
		session("pdfArray" & pdfToken) = pdfArray
		pdfArray2 = session("pdfArray" & pdfToken)

		Response.Write("<br>pdfArray(0,routineState): " & pdfArray2(0,routineState) & "<br>")

		totalPdfs = UBound(pdfArray2,2)
		lastName = pdfArray(0,0)
		ID = pdfArray(1,0)
		lbl = pdfArray(2,0)
		gc = groupCode
		currentJob = 0

		'response.write("<br>session('pdfArray' & pdfToken): " & session("pdfArray" & pdfToken))
		'response.end

		call createFirstOrSinglePdf(totalPdfs, lastName, ID, lbl, gc, pdfJob, currentJob, pdfToken)


	' this is a single PDF request
	Else
		call createFirstOrSinglePdf(1, lastName, ID, lbl, gc, pdfJob, 1, pdfToken)
	end if

Elseif routineState >= totalPdfsCookie then
		Response.Write("PDFs all successfully created.<br>")
		response.write("routineState: " & routineState)
		Response.Write("<br>totalPdfs cookie: " & Request.Cookies("totalPdfs" & pdfToken))	
		destinationURL = "generatePdfZip.php?&pdfToken=" & pdfToken & "&gc=" & groupCode
end if


response.write("<br><br>routineState variable: " & routineState)
response.write("<br>totalPdfsCookie: " & totalPdfsCookie & "<br><br>")

if ( (pdfJob = "batch") AND ( routineState <= totalPdfsCookie ) AND (routineState <> 0) ) then
	pdfArray = session("pdfArray" & pdfToken)
	'response.write("<br>session('pdfArray' & pdfToken): " & session("pdfArray" & pdfToken))
	currentJob = cInt(currentJob) + 1

	response.write("<br>total PDFS cookie: " & Request.Cookies("totalPdfs" & pdfToken) & "<br>")
	Response.Write("routine state cookie: " & Request.Cookies("routineState" & pdfToken) & "<br>")
	Response.Write("currentJob: " & currentJob & "<br>")
	Response.Write("pdfArray(0,routineState): " & pdfArray(0,routineState) & "<br>")

	destinationURL = "../instruments/generateHTML3.asp?"
	destinationURL = destinationURL & "lastName=" & pdfArray(0,routineState)
	destinationURL = destinationURL & "&ID=" & pdfArray(1,routineState)
	destinationURL = destinationURL & "&lbl=" & pdfArray(2,routineState)
	destinationURL = destinationURL & "&pdfToken=" & pdfToken
	destinationURL = destinationURL & "&gc=" & groupCode
	destinationURL = destinationURL & "&currentJob=" & currentJob
	destinationURL = destinationURL & "&batchTotal=" & batchTotal
	destinationURL = destinationURL & "&pdfJob=" & pdfJob
end if

if (pdfJob = "singleDone") then
	progressCookie = "routineState" & pdfToken
	routineState = "100%"
	Response.Cookies("routineState" & pdfToken) = "100%"

	' Update the pdfToken
	SQL = "SELECT userinfo.pdfToken, userinfo.ID FROM instruments.userinfo WHERE userinfo.ID = " & ID
	rsDB.Open SQL, instConn, 1, 3
	rsDB("pdfToken") = pdfToken
	rsDB.Update
	rsDB.Close
	response.write(SQL & "<br>")
	response.write("single Done!<br>")
	destinationURL = "done"
	'response.end

end if

if (pdfJob = "batchZipped") then
	progressCookie = "routineState" & pdfToken
	routineState = "99%"
	Response.Cookies("routineState" & pdfToken) = routineState

' get logID of group 
	set rsDB = Server.CreateObject("ADODB.Recordset")
	rsDB.Open "SELECT info.*,infoinfo.* FROM log.info INNER JOIN log.infoinfo ON info.logID = infoinfo.logID WHERE groupCode='" & groupCode & "'", logConn,1,3
	if not rsDB.EOF then
		rsDB.Close
	end if
	SQL = "SELECT info.logID FROM log.info WHERE info.groupCode = '" & groupCode & "'"
	rsDB.Open SQL,logConn,1,1
	if not rsDB.BOF and not rsDB.EOF then
		logID = rsDB("logID")
	end if
	rsDB.Close

' Update the groupPdfToken
	SQL = "SELECT infoinfo.groupPdfToken, infoinfo.logID FROM log.infoinfo WHERE infoinfo.logID = '" & logID & "'"
	rsDB.Open SQL, logConn, 1, 3
	rsDB("groupPdfToken") = pdfToken
	rsDB.Update
	rsDB.Close

' Update cookie to notify user that zip file is ready
	routineState = "100%"
	Response.Cookies("routineState" & pdfToken) = routineState

	response.write("batch zipped done!")
	destinationURL = "done"
	'response.end

end if
%>
<!DOCTYPE html>
<html>
<head>
	<meta charset="UTF-8">
	<%	if not ( destinationURL = "done" ) then %>
		<meta http-equiv="refresh" content="0;URL='<%=destinationURL%>'" />
	<% end if %>
	<title></title>
</head>
<body>
<%=destinationURL%>
</body>
</html>