<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<!--#include virtual='/ssi/functions_extras.asp'-->

<%
if not session("passAccess") then Response.Redirect("login.asp?task=logout")
Server.ScriptTimeout = 300

'fix composites that are deactivated but have no lblVersions for reports_db_instruments.asp
'update composites set lblVersion='13C' WHERE isnull(lblVersion) and activeRecord=false

readnew =  2 '1-chooses new file, 2-chooses original file
writenew = 0 '1-updates a new file with the current file data
copynew =  0 '1-saves original file to a backup, moves the new file into the original file

if readnew > 0 then
	writenew=0
	copynew=0
end if
if writenew=1 then
	readnew=0
	copynew=0
end if
if copynew = 1 then
	writenew=0
	readnew=0
end if

serverLogFileName = server.MapPath("/results/dblog/instruments.txt")
bkupServerLogFileName = server.MapPath("/results/dblog/instruments_" & replace(replace(replace(Now,"/","_")," ","_"),":","_") & ".txt")
newServerLogFileName = server.MapPath("/results/dblog/instruments_JW.txt")
if readnew = 1 then
	serverLogFileName = newServerLogFileName
end if
response.write("<br>Path=" & serverLogFileName)
response.write("<br>Backup=" & bkupServerLogFileName)
response.write("<br>New=" & newServerLogFileName)

set fs = CreateObject("Scripting.FileSystemObject")

if copynew then
	if fs.fileExists(serverLogFileName) AND fs.fileExists(newServerLogFileName) then
		if fs.fileExists(bkupServerLogFileName) then
			Set f2 = fs.GetFile(bkupServerLogFileName)
			copyBkup = server.MapPath("/results/dblog/instruments_" & replace(replace(replace(Now,"/","_")," ","_"),":","_") & ".txt")
			f2.Copy (copyBkup)
			response.write("<br>Backup path copied to: " & copyBkup)
			set f2 = nothing
			Set f2 = fs.GetFile(bkupServerLogFileName)
			f2.Delete
			response.write("<br>Backup path removed from: " & bkupServerLogFileName)
			set f2 = nothing
		end if
		Set f2 = fs.GetFile(serverLogFileName)
		f2.Move (bkupServerLogFileName)
		response.write("<br>Orig path moved to: " & bkupServerLogFileName)
		set f2 = nothing
		Set f2 = fs.GetFile(newServerLogFileName)
		f2.Move (serverLogFileName)
		response.write("<br>New path moved to: " & serverLogFileName)
		set f2 = nothing
	end if
else
	if fs.fileExists(serverLogFileName) then

		if writenew = 1 then
			set rsDBfunction2 = Server.CreateObject("ADODB.Recordset")
			subSQL = "SELECT groupCode FROM info WHERE groupTypeID=2 GROUP BY groupCode" 'get all groups that are 360's
			rsDBfunction2.open subSQL, logConn,0,1
			groupList360 = ""
			while not rsDBfunction2.eof
				if groupList360 <> "" then groupList360 = groupList360 & ";" 'add separator
				groupList360 = groupList360 & rsDBfunction2("groupCode") 'add group code
				rsDBfunction2.movenext
			wend
			rsDBfunction2.close
			set rsDBfunction2 = nothing
		end if

		fieldCount = 7
		dim logArray
		firstLine = 1

		'delete new file if exists
		if writenew = 1 then
			if fs.fileExists(newServerLogFileName) then
				Set f2 = fs.GetFile(newServerLogFileName)	
				f2.Delete
				set f2 = nothing
			end if
			Set f2 = fs.CreateTextFile(newServerLogFileName, True) 'create new file
			f2.close
			set f2 = nothing
			set f2 = fs.OpenTextFile( newServerLogFileName , 8 )' ForReading = 1, ForWriting = 2, ForAppending = 8
		end if
		
		set f = fs.OpenTextFile( serverLogFileName , 1 )' ForReading = 1, ForWriting = 2, ForAppending = 8
		do while not f.atEndOfStream ' get last line in file
			lastLine = f.readLine
			testLogArray = split(lastLine,",")
			tsize = ubound(testLogArray)+1
			if tsize < fieldCount then
				if firstLine = 1 then
					lastLine="0=endDate,1=totalAsiTotal,2=totalOasiTotal,3=totalAssetTotal,4=totalAsiTotal360,5=totalTotalTotal,6=totalGroupCodeTotal"
					firstLine = 0
				else
					'add extra field
					if writenew = 1 then
						endDate=cStr(testLogArray(0))
						rangeAsiTotal360 = getPeriodEvaluatorCount("", endDate, 0, "", 0, 1, groupList360)
						if rangeAsiTotal360 < 0 or rangeAsiTotal360 = "" then rangeAsiTotal360 = 0
						rangeAsiDeactivateTotal360 = getPeriodEvaluatorCount("", endDate, 0, "", 1, 0, groupList360)
						if rangeAsiDeactivateTotal360 < 0 or rangeAsiDeactivateTotal360 = "" then rangeAsiDeactivateTotal360 = 0
						rangeAsiTotal360 = rangeAsiTotal360 - rangeAsiDeactivateTotal360
					else
						rangeAsiTotal360 = ""
					end if
					lastLine = cDate(cStr(testLogArray(0))) & "," & testLogArray(1) & "," & testLogArray(2) & "," & testLogArray(3) & "," & rangeAsiTotal360 & "," & testLogArray(4) & "," & testLogArray(5)
				end if
			end if
			if writenew = 1 then
				f2.writeLine lastLine 'add new line
			end if
			response.write("<br><b>logArray=" & lastLine & "</b>")
		loop
		f.close
		set f = nothing
		
		if writenew = 1 then
			f2.close
			set f2 = nothing

'			set f2 = fs.OpenTextFile( newServerLogFileName , 8 ,true )' ForReading = 1, ForWriting = 2, ForAppending = 8
'			endDate="1/7/2012"
'			rangeAsiTotal360 = getPeriodEvaluatorCount("", endDate, 0, "", 0, 1, groupList360)
'			rangeAsiDeactivateTotal360 = getPeriodEvaluatorCount("", endDate, 0, "", 1, 0, groupList360)
'			rangeAsiTotal360 = rangeAsiTotal360 - rangeAsiDeactivateTotal360
'			f2.writeline "1/7/2012,25114,2598,119," & rangeAsiTotal360 & ",27831,934"
'			endDate="1/14/2012"
'			rangeAsiTotal360 = getPeriodEvaluatorCount("", endDate, 0, "", 0, 1, groupList360)
'			rangeAsiDeactivateTotal360 = getPeriodEvaluatorCount("", endDate, 0, "", 1, 0, groupList360)
'			rangeAsiTotal360 = rangeAsiTotal360 - rangeAsiDeactivateTotal360
'			f2.writeline "1/14/2012,25175,2637,121," & rangeAsiTotal360 & ",27933,936"
'			endDate="1/21/2012"
'			rangeAsiTotal360 = getPeriodEvaluatorCount("", endDate, 0, "", 0, 1, groupList360)
'			rangeAsiDeactivateTotal360 = getPeriodEvaluatorCount("", endDate, 0, "", 1, 0, groupList360)
'			rangeAsiTotal360 = rangeAsiTotal360 - rangeAsiDeactivateTotal360
'			f2.writeline "1/21/2012,25203,2655,121," & rangeAsiTotal360 & ",27979,937"
'			endDate="1/28/2012"
'			rangeAsiTotal360 = getPeriodEvaluatorCount("", endDate, 0, "", 0, 1, groupList360)
'			rangeAsiDeactivateTotal360 = getPeriodEvaluatorCount("", endDate, 0, "", 1, 0, groupList360)
'			rangeAsiTotal360 = rangeAsiTotal360 - rangeAsiDeactivateTotal360
'			f2.writeline "1/28/2012,25234,2668,121," & rangeAsiTotal360 & ",28023,938"
'			endDate="2/4/2012"
'			rangeAsiTotal360 = getPeriodEvaluatorCount("", endDate, 0, "", 0, 1, groupList360)
'			rangeAsiDeactivateTotal360 = getPeriodEvaluatorCount("", endDate, 0, "", 1, 0, groupList360)
'			rangeAsiTotal360 = rangeAsiTotal360 - rangeAsiDeactivateTotal360
'			f2.writeline "2/4/2012,25245,2675,121," & rangeAsiTotal360 & ",28041,941"
'			endDate="2/11/2012"
'			rangeAsiTotal360 = getPeriodEvaluatorCount("", endDate, 0, "", 0, 1, groupList360)
'			rangeAsiDeactivateTotal360 = getPeriodEvaluatorCount("", endDate, 0, "", 1, 0, groupList360)
'			rangeAsiTotal360 = rangeAsiTotal360 - rangeAsiDeactivateTotal360
'			f2.writeline "2/11/2012,25249,2675,121," & rangeAsiTotal360 & ",28045,941"
'			f2.close
'			set f2 = nothing
		end if
	
	end if 'if fs.fileExists(serverLogFileName) then
end if 'if copynew then
set fs = nothing
%>