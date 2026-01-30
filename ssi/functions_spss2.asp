<%
'	ver 1/25/7
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	<!--#include virtual='/ssi/functions_spss.asp'-->

'	Functions & subs
'	makeDatafile()
'	noComma()
'	validateField()
'response.write("functions_spss2.asp")
	dim mdRecordCtr, continueWrite, noRecords
	mdRecordCtr = Request.QueryString("mdRecordCtr") 'allows for appending to existing file
	if mdRecordCtr = null or cStr(mdRecordCtr) = "" then
		mdRecordCtr=-1
	end if
	mdRecordCtr=CLng(mdRecordCtr)
	continueWrite=0

	sub makeDatafile(subSQL,subFileName,subUserPrivacy)

		dim tsOld, fOld, fOldRace, subFileNameRace, tsOldRace
		
		if groupCodes = "9001" then subSQL="SELECT contact.*, userInfo.*, demog.*, inventory_values.*, factorA.* FROM (((contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN inventory_values ON contact.ID = inventory_values.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID) INNER JOIN factorA ON contact.ID = factorA.ID WHERE activeRecord=true AND (contact.lblVersion='13R' AND contact.groupCode=9001) ORDER BY contact.ID" 'factor analysis project  3/8/2002
		rsDB.CursorLocation = 3
		rsDB.Open subSQL, instConn, 1,3
		if not rsDB.EOF and not rsDB.BOF then ' records found
			rsDB.MoveFirst
			if groupCodes = "" then rsDB.Filter = "groupCode < 9000 OR groupCode > 9998"' exclude admin group
			
			'subFileNameRace = left(subFileName,len(subFileName)-4) & "_plusRace.csv" 'remove ".asi" from original
			subSpssFileOld = Server.MapPath("/results") & "\spss\" & subFileName
			'subSpssFileOldRace = Server.MapPath("/results") & "\spss\" & subFileNameRace

			'Set fsOld = Server.CreateObject("Scripting.FileSystemObject") 'replaced 2017-30-1 MC
			Set tsOld = Server.CreateObject("ADODB.Stream")
			tsOld.Mode = adModeReadWrite
			tsOld.Open
			tsOld.Position = 0
			tsOld.Charset = "UTF-8"

			'Set fsOldRace = Server.CreateObject("Scripting.FileSystemObject") 'replaced 2017-30-1 MC
			'Set tsOldRace = Server.CreateObject("ADODB.Stream")
			'tsOldRace.Mode = 3
			'tsOldRace.Open
			'tsOldRace.Position = 0
			'tsOldRace.Charset = "UTF-8"

			if mdRecordCtr < 0 then
				' fsOld.CreateTextFile subSpssFileOld 'replaced 2017-30-1 MC

				'deleted 2017-30-1 MC. We no longer need to get the file, as we will be writing to stream
				'set fOld = fsOld.GetFile(subSpssFileOld)

				'deleted 2017-30-1 MC. We no longer need to open the file, as we will be writing to stream
				'set tsOld = fOld.OpenAsTextStream(2,-2)	' if a file exists, overwrite it

				'tsOld.WriteLine(oldSpssColumnHead) ' Write data file column header w/line feed 'replaced 2017-30-1 MC
				'tsOld.WriteText oldSpssColumnHead,1 ' Write data stream column header w/line feed (option 1)
				
				'tsOld.SaveToFile subSpssFileOld,2 'save file


				'fsOldRace.CreateTextFile subSpssFileOldRace 'replaced 2017-30-1 MC
				'set fOldRace = fsOldRace.GetFile(subSpssFileOldRace)
				'set tsOldRace = fOldRace.OpenAsTextStream(2,-2)	' if a file exists, overwrite it
				oldSpssColumnHeadRace = oldSpssColumnHead & ",RACE1,RACE2,RACE3,RACE4,RACE5,RACE6"
				
				subSPSSstringOld = oldSpssColumnHeadRace
				'subSPSSstringOldRace = oldSpssColumnHeadRace

				'tsOldRace.WriteLine(oldSpssColumnHeadRace) ' Write data file column header w/line feed 'replaced 2017-30-1 MC
				'tsOldRace.WriteText oldSpssColumnHeadRace,1 ' Write data stream column header w/line feed (option 1)

				'tsOldRace.SaveToFile subSpssFileOldRace,2 'save file
			else
				'set fOld = fsOld.GetFile(subSpssFileOld) 'replaced 2017-30-1 MC
				subSPSSstringOld = tsOld.LoadFromFile(subSpssFileOld)
				
				'Move the position to the end of the stream...
				'and move the position two bytes back in order to remove the automatic line break
				tsOld.Position = (tsOld.Size-2)

				'set tsOld = fOld.OpenAsTextStream(8,-2)	' if a file exists, append it 'removed 2017-30-1 MC

				'set fOldRace = fsOldRace.GetFile(subSpssFileOldRace) 'replaced 2017-30-1 MC
				'subSPSSstringOldRace = tsOldRace.LoadFromFile(subSpssFileOldRace)
				'set tsOldRace = fOldRace.OpenAsTextStream(8,-2)	' if a file exists, append it 'removed 2017-30-1 MC

				'Move the position to the end of the stream...
				'tsOldRace.Position = (tsOldRace.Size-2)
				'response.end

			end if
			
			noRecords=rsDB.RecordCount

			dim raceValues(), raceSel(), newRace(), oldRace(), raceValue20(), rowCtr,fileCtr,strConCat
			redim raceValues(noRecords)
			redim raceSel(noRecords)
			redim newRace(noRecords)
			redim oldRace(noRecords)
			redim raceValue20(noRecords)
			rowCtr=0
			
			
			while not rsDB.EOF
				
				if rowCtr > mdRecordCtr then 'adjusts how many rows to skip before processing
					'compute old and new ethnicity values
					raceValues(rowCtr)=0
					raceSel(rowCtr)=0
					for i=59 to 77	'newRace 1-19
						if validateField(rsDB(demogOld(1,i)),demogOld(3,i)) = 1 then
							raceValues(rowCtr)=raceValues(rowCtr)+1 'number of selections
							raceSel(rowCtr)=i-56 'last selection found
						end if
					next
					raceValue20(rowCtr)=validateField(rsDB("newRace20"),"b1")
					newRace(rowCtr)=validateField(rsDB("newRace"),0)
					oldRace(rowCtr)=validateField(rsDB("race"),0)				
					'end compute old and new ethnicity values
					
	'				+++++	Load the 45 questions
					subStringQ = ""
					for c = 1 to 45
						if session("passAccess") then ' only add 45 raw questions to old file if an admin is logged in
							subStringQ = subStringQ & "," & checkNull(rsDB("q" & c),"num")
							else
								subStringQ = subStringQ & ",0" ' do not include 45 q's anymore  2/14/7
						end if

					next

			
					if groupCodes = "9001" then ' factor analysis project  3/8/2002	
						for c = 46 to 50
							subStringQ = subStringQ & "," & checkNull(rsDB("q" & c),"num")
						next
					end if
					'response.write "<br>" & subStringQ 'jwtest
					
	'				+++++	Create an OLD style SPSS line
	'				lblVersion = right(rsDB("lblVersion"),1)
					lblVersion = Replace(rsDB("lblVersion")&"","13","") 'remove prefix
					subSPSSstringOld = subSPSSstringOld & vbCrLf & "13," & lblVersion
					'subSPSSstringOld = rowCtr & ",13," & lblVersion 'for testing 'jwtest
					
	'				Load all fields from the db
	'				Ignore columns 1 & 2, TYPE & FORM
					strConCat=""
					for c = 2 to 31 ' column 32 = part time homemaker (Use 32-1 for the array)
						newStringData =  "," & validateField(rsDB(demogOld(1,c)),demogOld(3,c))
						if demogOld(6,c) and subUserPrivacy then ' private field, privacy requested
							newStringData = "," ' do not include data
						end if					
						strConCat = strConCat & newStringData
					next
					subSPSSstringOld = subSPSSstringOld & strConCat
									
	'				Add 45 questions
					subSPSSstringOld = subSPSSstringOld & subStringQ
					
	'				Add the rest of the fields
					strConCat=""
					for c = 33 to 36
						newStringData =  "," & validateField(rsDB(demogOld(1,c)),demogOld(3,c))
						if demogOld(6,c) then ' potentially private field
							if subUserPrivacy or rsDB("personalPrivacy") then newStringData = "," ' group wide privacy requested or individual participant privacy requested
						end if
								
						strConCat = strConCat & newStringData
					next
					subSPSSstringOld = subSPSSstringOld & strConCat
					
					'oldRace and newRace value conversion if needed
					'lead oldRace the way it is if not null
					dim newRaceValue, oldRaceValue, oldRace6Values
					newRaceValue=newRace(rowCtr)
					oldRace6Values = ""
					for r=1 to 6
						oldRace6Values = oldRace6Values & "," & validateField(rsDB("race" & r),"b1")
					next
					
					if oldRace(rowCtr)=null or trim(oldRace(rowCtr))="" or isnull(oldRace(rowCtr)) or len(oldRace(rowCtr))=0 or oldRace(rowCtr)=99 then
						dim oldRaceSel, raceCnt
						raceCnt=0
						oldRaceSel=oldRace(rowCtr)
						if validateField(rsDB("race1"),"b1")=1 or validateField(rsDB("race2"),"b1")=1 then
							raceCnt=raceCnt+1
							oldRaceSel=1
						end if
						if validateField(rsDB("race3"),"b1")=1 then
							raceCnt=raceCnt+1
							oldRaceSel=3
						end if
						if validateField(rsDB("race4"),"b1")=1 then
							raceCnt=raceCnt+1
							oldRaceSel=4
						end if
						if validateField(rsDB("race5"),"b1")=1 then
							raceCnt=raceCnt+1
							oldRaceSel=5
						end if
						if validateField(rsDB("race6"),"b1")=1 then
							raceCnt=raceCnt+1
							oldRaceSel=6
						end if
						if raceCnt>1 then
							oldRaceSel=98
						elseif raceCnt=0 then
							oldRaceSel=99
						end if
						oldRace(rowCtr)=oldRaceSel
					end if
					oldRaceValue=oldRace(rowCtr)
	
					if raceValues(rowCtr)=0 then 'newRace 1-19 are not checked
						if (oldRace(rowCtr)=null or trim(oldRace(rowCtr))="" or isnull(oldRace(rowCtr)) or len(oldRace(rowCtr))=0 or oldRace(rowCtr)=99) and raceValue20(rowCtr) = 0 then
							newRaceValue=""
						elseif oldRace(rowCtr)=null or trim(oldRace(rowCtr))="" or isnull(oldRace(rowCtr)) or len(oldRace(rowCtr))=0 or oldRace(rowCtr)=99 or raceValue20(rowCtr) > 0 then
							newRaceValue=99
						end if
						if oldRace(rowCtr)=null or trim(oldRace(rowCtr))="" or isnull(oldRace(rowCtr)) or len(oldRace(rowCtr))=0 or oldRace(rowCtr)=99 then
							oldRaceValue=99
						end if
					elseif raceValues(rowCtr)>0 and newRaceValue=99 then
						'illegal: cannot have declined race value selection with race values
						if raceValues(rowCtr)=1 and validateField(rsDB(demogOld(1,76)),demogOld(3,76))=1 then 'check race19 (other race)
							newRaceValue=97		'other race selected
							if oldRace(rowCtr)=null or trim(oldRace(rowCtr))="" or isnull(oldRace(rowCtr)) or len(oldRace(rowCtr))=0 or oldRace(rowCtr)=99 then
								oldRaceValue=9
							end if
						elseif raceValues(rowCtr)>1 then
							newRaceValue=98 	'more than 1
							if oldRace(rowCtr)=null or trim(oldRace(rowCtr))="" or isnull(oldRace(rowCtr)) or len(oldRace(rowCtr))=0 or oldRace(rowCtr)=99 then
								oldRaceValue=98
							end if
						else
							newRaceValue=raceSel(rowCtr)	'selection
							if oldRace(rowCtr)=null or trim(oldRace(rowCtr))="" or isnull(oldRace(rowCtr)) or len(oldRace(rowCtr))=0 or oldRace(rowCtr)=99 then
								if raceSel(rowCtr)=2 then
										oldRaceValue=3
								elseif raceSel(rowCtr)=3 then
										oldRaceValue=1
								elseif raceSel(rowCtr) >= 8 and raceSel(rowCtr) <= 18 then
										oldRaceValue=4
								elseif raceSel(rowCtr) >= 4 and raceSel(rowCtr) <= 7 then
										oldRaceValue=5
								else
									oldRaceValue=6
								end if
							end if
						end if
					end if
					
					newStringData =  "," & oldRaceValue
					if demogOld(6,37) then ' potentially private field
						if subUserPrivacy or rsDB("personalPrivacy") then newStringData = "," ' group wide privacy requested or individual participant privacy requested
					end if
					subSPSSstringOld = subSPSSstringOld & newStringData
	
					newStringData =  "," & newRaceValue
					if demogOld(6,38) then ' potentially private field
						if subUserPrivacy or rsDB("personalPrivacy") then newStringData = "," ' group wide privacy requested or individual participant privacy requested
					end if
					subSPSSstringOld = subSPSSstringOld & newStringData
	
					strConCat=""
					for c = 39 to 57
						if demogOld(1,c)="city" then
							city = trim(rsDB("city") & "")
							state = trim(rsDB("state") & "")
							zipcode = trim(rsDB("zip") & "")
							citstzip = ""
							if city = "" and state = "" and zipcode = "" then
								citstzip = ""
							elseif city <> "" and state = "" and zipcode = "" then
								citstzip = city
							elseif city <> "" and state <> "" and zipcode = "" then
								citstzip = city & ", " & state
							elseif city <> "" and state <> "" and zipcode <> "" then
								citstzip = city & ", " & state & " " & zipcode
							elseif city <> "" and state = "" and zipcode <> "" then
								citstzip = city & " " & zipcode
							elseif city = "" and state <> "" and zipcode <> "" then
								citstzip = state & " " & zipcode
							elseif city = "" and state <> "" and zipcode = "" then
								citstzip = state
							elseif city = "" and state = "" and zipcode <> "" then
								citstzip = zipcode
							end if
							newStringData =  "," & replace(citstzip,",",";")
						else
							newStringData =  "," & validateField(replace(rsDB(demogOld(1,c))&"",",",";"),demogOld(3,c))
						end if
						if demogOld(6,c) then ' potentially private field
							if subUserPrivacy or rsDB("personalPrivacy") then newStringData = "," ' group wide privacy requested or individual participant privacy requested
						end if
								
						strConCat = strConCat & newStringData
					next
					subSPSSstringOld = subSPSSstringOld & strConCat
					
					'lbl_year field (goes after lbl_date field
					newStringData = "," & Year(rsDB("lbldate"))
					if demogOld(6,58) then ' potentially private field
						if subUserPrivacy or rsDB("personalPrivacy") then newStringData = "," ' group wide privacy requested or individual participant privacy requested
					end if
					subSPSSstringOld = subSPSSstringOld & newStringData
					
					'new race fields 1-19
					'newRace, newRace1-19: i=38, 58-76; demog(0,i)=83, 103-121 (order) -- oldRace called race is at 82 for demog(0,i) and 37 for i
					'demog(1,i)=db col name; demog(2,i)=spss column name, demog(3,1)=value translation, demog(4,1)=col position, demog(5,1)=col width, demog(6,1)=private data
					strConCat=""
					for c = 59 to 77
						newStringData =  "," & validateField(rsDB(demogOld(1,c)),demogOld(3,c))
						if demogOld(6,c) then ' potentially private field
							if subUserPrivacy or rsDB("personalPrivacy") then newStringData = "," ' group wide privacy requested or individual participant privacy requested
						end if
								
						strConCat = strConCat & newStringData
					next
					subSPSSstringOld = subSPSSstringOld & strConCat
					
					strConCat=""
					for c = 78 to demogOldCount-1 ' subtract 1 because the array starts at zero
						newStringData =  "," & validateField(rsDB(demogOld(1,c)),demogOld(3,c))
						if demogOld(6,c) then ' potentially private field
							if subUserPrivacy or rsDB("personalPrivacy") then newStringData = "," ' group wide privacy requested or individual participant privacy requested
						end if
								
						strConCat = strConCat & newStringData
					next

						subSPSSstringOld = subSPSSstringOld & strConCat & oldRace6Values
						subSPSSstringOldRace = subSPSSstringOld & oldRace6Values

				end if 'rowCtr > mdRecordCtr

				rowCtr=rowCtr+1 'increment rows processed
				
				if rowCtr > mdRecordCtr+1000 then
					mdRecordCtr=rowCtr-1 'increment # of records processed
					'if mdRecordCtr > 50001 then 'jwtest
						'continueWrite=0 'done processing
					'else 'jwtest
						continueWrite=1 'continue to append data
					'end if 'jwtest
					rsDB.MoveLast 'redirect the page to reset the timeouts
				else
					continueWrite=0 'done processing
				end if
				
				'if rowCtr = 50 then continueWrite=0

				rsDB.MoveNext
			wend

			'subSPSSstringOld = oldSpssColumnHead & vbCrLf & subSPSSstringOld
			'subSPSSstringOldRace = oldSpssColumnHeadRace & vbCrLf & subSPSSstringOldRace

			tsOld.WriteText subSPSSstringOld,1 ' Write to stream w/line feed
			tsOld.SaveToFile subSpssFileOld,2 'save file

			'tsOld.WriteText subSPSSstringOldRace,1 ' Write to stream w/line feed
			'tsOld.SaveToFile subSpssFileOldRace,2 'save file


			'EndTime = Now() 'jwtest
			'Response.Write("<br>Total seconds=" & DateDiff("s", StartTime, EndTime)) 'jwtest
			rsDB.Close
			Set rsDB = Nothing
			
			
			tsOld.close
			'tsOldRace.close
			Set	fsOld = nothing
			Set	fsOldRace = nothing
			Set fOld = nothing
			Set fOldRace = nothing
			Set tsOld = nothing
			'Set tsOldRace = nothing

			if continueWrite=0 then		
				Response.Write("<tr><td colspan='2'><ul>")
				'if session("passAccess") then Response.Write("<li>The file <a href='" & "../" & "results/spss/" & subFileName & "' class='linkMed'>" & subFileName & "</a> has been created <font color='#009900'><b>successfully</b></font>.<br>(Use with Old ASI template)<br>&nbsp;</li>" & chr(10))
				if session("passAccess") then Response.Write("<li>The file <a href='" & "../" & "results/spss/" & subFileName & "' class='linkMed'>" & subFileName & "</a> has been created <font color='#009900'><b>successfully</b></font>.<br>&nbsp;</li>" & chr(10))
				'if session("passAccess") then Response.Write("<li>The file <a href='" & "../" & "results/spss/" & subFileNameRace & "' class='linkMed'>" & subFileNameRace & "</a> has been created <font color='#009900'><b>successfully</b></font>.<br>(Includes original 6 race values)<br>&nbsp;</li>" & chr(10))
				Response.Write("<li><b>Right Click</b> on the name of the successfully created file listed above then choose 'Save As' or 'Save Link As' to download and save the data file.<br>&nbsp;</li>" & chr(10))
				'Response.Write("<li>Replace the .asi extension in the filename with .txt when saving<br>to save the raw data file as a regular text file.</li>" & chr(10))
				Response.Write("<li>The file is saved in the 'results/spss/' folder on the web server.<br><br></li>" & chr(10))
				if groupCodes = "9001" then 'factor analysis project  3/8/2002
					Response.Write("<li><b>" & rowCtr & " records</b> are in this data file for the Factor Analysis group 9001.</li>" & chr(10))
				else
					Response.Write("<li><b>" & rowCtr & " records</b> are in this data file " & fromGroups & ".</li>" & chr(10))
				end if
				Response.Write("</ul>")
			end if
			
		else ' no records
			Response.Write("<tr><td colspan='2'>")
			Response.Write("<ul><li><font color='#990000'>No records for this group could be found.</font></li>" & chr(10))
			Response.Write("<li>Make sure that ASI's or OASI's exist for the group<br>you are attempting to make an SPSS file for.</li></ul><br>&nbsp;" & chr(10))
		end if '	not rsDB.EOF and not rsDB.BOF
		Response.Write("</td></tr>" & chr(10))
	end sub
	
	function noComma(textString)
		if isNull(textString) then
			textString = ""
			else
				textString = replace(textString,",",";")' replace ,
			'	textString = replace(textString,chr(34),";") ' replace "
			'	textString = replace(textString,chr(39),";") ' replace '
		end if
		noComma = textString
	end function
	
	function validateField(subValue,subType)
'		Response.Write("; oldValue=" & subValue)
		select case subType
			case "0" ' drop down or radio form field
				if subValue = "0" or subValue = "" then subValue = null
			case "1" ' numeric field
				subValue = checkNull(subValue,"num")
			case "b1" ' boolean  t/f (1 and 0 result)
				subValue = checkNull(subValue,"t/f")
'				Response.Write("; subValue=" & subValue)
				if subValue then subValue = 1 else subValue = 0  ' 1=Yes, 0=no
			case "b" ' boolean  t/f (2 and 1 result)
				subValue = checkNull(subValue,"t/f")
'				Response.Write("; subValue=" & subValue)
				if subValue then subValue = 2 else subValue = 1  ' 2=Yes, 1=no
			case else ' text field
				subValue = checkNull(noComma(subValue),subType)
		end select
			
'		Response.Write("; validValue=" & subValue)
		
		if subValue = "6" and subValue = "9" then subValue = null' # of children : 0 reserved for zero, 9 = no entry
		validateField = subValue
	end function
%>
