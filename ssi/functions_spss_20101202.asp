<%
'	ver 1/25/7
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	<!--#include virtual='/ssi/functions_spss.asp'-->

'	Functions & subs
'	makeDatafile()
'	noComma()
'	validateField()

	sub makeDatafile(subSQL,subFileName,subUserPrivacy)
		'response.write("<br>" & subSQL)
		if groupCodes = "9001" then subSQL="SELECT contact.*, userInfo.*, demog.*, inventory_values.*, factorA.* FROM (((contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN inventory_values ON contact.ID = inventory_values.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID) INNER JOIN factorA ON contact.ID = factorA.ID WHERE activeRecord=true AND (contact.lblVersion='13R' AND contact.groupCode=9001) ORDER BY contact.ID" 'factor analysis project  3/8/2002
		'evaluate new race data and recompute newRace value if necessary from newRace1-19 fields
		'newRace, newRace1-19: i=38, 58-76; demog(0,i)=83, 103-121 (order)
		'demog(1,i)=db col name; demog(2,i)=spss column name, demog(3,1)=value translation, demog(4,1)=col position, demog(5,1)=col width, demog(6,1)=private data
		
		'sample sql statment:
		'SELECT contact.*, userInfo.*, demog.*, inventory_values.* FROM ((contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN inventory_values ON contact.ID = inventory_values.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID WHERE ((contact.lblVersion='13R') AND inventory_values.q1 IS NOT NULL) AND ((contact.groupCode=9115)) AND activeRecord=true and contact.ID=27987 ORDER BY lastName
		
		'sample demog sql:

		'SELECT spss.oldSpssOrder, spss.columnName, spss.spssColumnName, spss.validationCode, spss.oldSpssColumnPos, spss.oldSpssColumnWidth, spss.privateData FROM spss WHERE oldSpssInclude=true ORDER BY oldSpssOrder ASC
		'response.write("<br>SQL1= " & subSQL)
		'if session("adminID")=21 then
		'	subSQL="SELECT contact.*, userInfo.*, demog.*, inventory_values.* FROM ((contact INNER JOIN demog ON contact.ID = demog.ID)"
		'	subSQL=subSQL & " INNER JOIN inventory_values ON contact.ID = inventory_values.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID"
		'	subSQL=subSQL & " WHERE ((contact.lblVersion='13R') AND inventory_values.q1 IS NOT NULL) AND activeRecord=true and contact.ID=17602 ORDER BY lastName"
		'end if
		'response.write("<br>admin=" & session("adminID") & "<br>SQL2= " & subSQL)
'jw		rowCtr=0
'jw		set ersDB = Server.CreateObject("ADODB.Recordset")
'jw		ersDB.CursorType = 3 'adOpenStatic
'jw		ersDB.Open subSQL, instConn, 1,3
'jw		Set rsDB = ersDB.Clone 'Perform the recordset clone

'jw		noRecords=ersDB.RecordCount
'jw		response.write("<br><font class='fontLarge'>Records: " & noRecords & "</font>")
		'dim raceValues(50000), raceSel(50000), newRace(50000), oldRace(50000), raceValue20(50000), rowCtr
'jw		dim raceValues(), raceSel(), newRace(), oldRace(), raceValue20(), rowCtr
'jw		redim raceValues(noRecords)
'jw		redim raceSel(noRecords)
'jw		redim newRace(noRecords)
'jw		redim oldRace(noRecords)
'jw		redim raceValue20(noRecords)
'jw		if not ersDB.EOF then
'jw			ersDB.MoveFirst
'jw		end if
'jw		while not ersDB.EOF ' records found
			'response.write("<br>row=" & rowCtr)
'jw			raceValues(rowCtr)=0
'jw			raceSel(rowCtr)=0
'jw			for i=58 to 76	'newRace 1-19
				'response.write("<br><b>" & i & ", " & demogOld(1,i) & ", " & demogOld(3,i) & ", " & validateField(ersDB(demogOld(1,i)),demogOld(3,i)) & ", " & ersDB(demogOld(1,i)) & "</b>")
'jw				if validateField(ersDB(demogOld(1,i)),demogOld(3,i)) = 1 then
'jw					raceValues(rowCtr)=raceValues(rowCtr)+1 'number of selections
'jw					raceSel(rowCtr)=i-56 'last selection found
'jw				end if
'jw			next
'jw			raceValue20(rowCtr)=validateField(ersDB("newRace20"),"b1")
'jw			newRace(rowCtr)=validateField(ersDB("newRace"),0)
'jw			oldRace(rowCtr)=validateField(ersDB("race"),0)
			
			'if rowCtr < 25 then
			'	response.write("ersdb=" & rowCtr & "<br>")
			'	else
			'	ersDB.MoveLast
			'end if
'jw			rowCtr=rowCtr+1
'jw			ersDB.MoveNext
'jw		wend
'jw		ersDB.Close
'jw		Set ersDB = Nothing

'jw		Response.Write("<tr><td colspan='" & colSpan & "'><font class='fontLarge'>Datafile Status</font><br><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'>" & chr(10))

		if groupCodes = "9001" then subSQL="SELECT contact.*, userInfo.*, demog.*, inventory_values.*, factorA.* FROM (((contact INNER JOIN demog ON contact.ID = demog.ID) INNER JOIN inventory_values ON contact.ID = inventory_values.ID) INNER JOIN userInfo ON contact.ID = userInfo.ID) INNER JOIN factorA ON contact.ID = factorA.ID WHERE activeRecord=true AND (contact.lblVersion='13R' AND contact.groupCode=9001) ORDER BY contact.ID" 'factor analysis project  3/8/2002
'		Response.Write("subSQL=" & subSQL)
		rsDB.Open subSQL, instConn, 1,3
		if not rsDB.EOF and not rsDB.BOF then ' records found
			rsDB.MoveFirst
			if groupCodes = "" then rsDB.Filter = "groupCode < 9000 OR groupCode > 9998"' exclude admin group
			subCount = 0
			
'			subSpssFileOld = Server.MapPath("/results") & "\spss\old_" & subFileName
			subSpssFileOld = Server.MapPath("/results") & "\spss\" & subFileName
			Set fsOld = Server.CreateObject("Scripting.FileSystemObject")
			fsOld.CreateTextFile subSpssFileOld
			set fOld = fsOld.GetFile(subSpssFileOld)
			set tsOld = fOld.OpenAsTextStream(2,-2)	' if a file exists, overwrite it
			tsOld.WriteLine(oldSpssColumnHead) ' Write data file column header w/line feed
			'response.write("<br><b>old=" & oldSpssColumnHead&"</b>")
			'response.write("<br>heading= " & oldSpssColumnHead)
			
			'subSpssFile = Server.MapPath("/results") & "\spss\oldnew_" & subFileName
			'Set fs = Server.CreateObject("Scripting.FileSystemObject")
			'fs.CreateTextFile subSpssFile
			'set f = fs.GetFile(subSpssFile)
			'set ts = f.OpenAsTextStream(2,-2)	' if a file exists, overwrite it
			'ts.WriteLine(spssColumnHead) ' Write data file column header w/line feed
			
			noRecords=rsDB.RecordCount
			response.write("<br><font class='fontLarge'>Records: " & noRecords & "</font>")
			Response.Write("<tr><td colspan='" & colSpan & "'><font class='fontLarge'>Datafile Status</font><br><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'>" & chr(10))
			'dim raceValues(50000), raceSel(50000), newRace(50000), oldRace(50000), raceValue20(50000), rowCtr
			dim raceValues(), raceSel(), newRace(), oldRace(), raceValue20(), rowCtr
			redim raceValues(noRecords)
			redim raceSel(noRecords)
			redim newRace(noRecords)
			redim oldRace(noRecords)
			redim raceValue20(noRecords)
			rowCtr=0
'			tCtr=0
'			mCtr=0

			server.ScriptTimeout = 4800
			while not rsDB.EOF
				'compute old and new ethnicity values
				'response.write("<br>row=" & rowCtr)
				raceValues(rowCtr)=0
				raceSel(rowCtr)=0
				for i=58 to 76	'newRace 1-19
					'response.write("<br><b>" & i & ", " & demogOld(1,i) & ", " & demogOld(3,i) & ", " & validateField(rsDB(demogOld(1,i)),demogOld(3,i)) & ", " & rsDB(demogOld(1,i)) & "</b>")
					if validateField(rsDB(demogOld(1,i)),demogOld(3,i)) = 1 then
						raceValues(rowCtr)=raceValues(rowCtr)+1 'number of selections
						raceSel(rowCtr)=i-56 'last selection found
					end if
				next
				raceValue20(rowCtr)=validateField(rsDB("newRace20"),"b1")
				newRace(rowCtr)=validateField(rsDB("newRace"),0)
				oldRace(rowCtr)=validateField(rsDB("race"),0)				
				'end compute old and new ethnicity values

				subCount = subCount + 1
				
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
				
'				+++++	Create an OLD style SPSS line
				lblVersion = right(rsDB("lblVersion"),1)
				subSPSSstringOld = "13," & lblVersion
'				Load all fields from the db
'				Ignore columns 1 & 2, TYPE & FORM
				for c = 2 to 31 ' column 32 = part time homemaker (Use 32-1 for the array)
					newStringData =  "," & validateField(rsDB(demogOld(1,c)),demogOld(3,c))
					if demogOld(6,c) and subUserPrivacy then ' private field, privacy requested
						newStringData = "," ' do not include data
					end if					
					subSPSSstringOld = subSPSSstringOld & newStringData
				next
								
'				Add 45 questions
				subSPSSstringOld = subSPSSstringOld & subStringQ
				
'				Response.Write("<br>c=" & 32 & ": order=" & demogOld(0,32) & ": demogOld(1,32)=" & demogOld(1,32) & " demogOld(4,32)=" & demogOld(4,32))
'				Add the rest of the fields
				for c = 33 to 36
'					Response.Write("<br>c=" & c & ": order=" & demogOld(0,c) & ": demogOld(1,c)=" & demogOld(1,c) & ", type=" & demogOld(3,c) & ", demogOld(4,c)=" & demogOld(4,c) & ", hdr=" & demogOld(2,c))
'					Response.Write("<br>c=" & c & ", value=" & validateField(rsDB(demogOld(1,c)),demogOld(3,c)) & ": 0: " & demogOld(0,c) & ": 1: " & demogOld(1,c) & ": 2: " & demogOld(2,c) & ": 3: " & demogOld(3,c) & ": 4: " & demogOld(4,c) & ": 5: " & demogOld(5,c) & ": 6: " & demogOld(6,c))
					newStringData =  "," & validateField(rsDB(demogOld(1,c)),demogOld(3,c))
'					response.write("<br><b>" & c & ", " & demogOld(1,c) & ", " & demogOld(3,c) & ", " & validateField(rsDB(demogOld(1,c)),demogOld(3,c)) & ", " & rsDB(demogOld(1,c)) & "</b>")
'					if c = 3 then newStringData = ",000000" ' ID field, do not include ever
					if demogOld(6,c) then ' potentially private field
						if subUserPrivacy then newStringData = "," ' group wide privacy requested
						if rsDB("personalPrivacy") then newStringData = "," ' individual participant privacy requested
					end if
							
					subSPSSstringOld = subSPSSstringOld & newStringData
				next
				
				'oldRace and newRace value conversion if needed
				'lead oldRace the way it is if not null
				dim newRaceValue, oldRaceValue
				newRaceValue=newRace(rowCtr)
				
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
					'response.write("<br>orig=" & oldRace(rowCtr) & ", oldRace=" & oldRaceSel & ", racecnt=" & raceCnt & ", race6=" & validateField(rsDB("race6"),"b1"))
					oldRace(rowCtr)=oldRaceSel
				end if
				oldRaceValue=oldRace(rowCtr)

				if raceValues(rowCtr)=0 then 'newRace 1-19 are not checked
					if oldRace(rowCtr)=null or trim(oldRace(rowCtr))="" or isnull(oldRace(rowCtr)) or len(oldRace(rowCtr))=0 or oldRace(rowCtr)=99 or raceValue20(rowCtr) = 0 then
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
					if subUserPrivacy then newStringData = "," ' group wide privacy requested
					if rsDB("personalPrivacy") then newStringData = "," ' individual participant privacy requested
				end if
				subSPSSstringOld = subSPSSstringOld & newStringData

				newStringData =  "," & newRaceValue
				if demogOld(6,38) then ' potentially private field
					if subUserPrivacy then newStringData = "," ' group wide privacy requested
					if rsDB("personalPrivacy") then newStringData = "," ' individual participant privacy requested
				end if
				subSPSSstringOld = subSPSSstringOld & newStringData
				'response.write("<br>newRaceValue=" & newRaceValue & ", oldRaceValue=" & oldRaceValue & ", raceValues=" & raceValues(rowCtr) & ", len(oldRace)=" & len(oldRace(rowCtr)))  ' & ", string=" & subSPSSstringOld)

				for c = 39 to 56
					newStringData =  "," & validateField(rsDB(demogOld(1,c)),demogOld(3,c))
					if demogOld(6,c) then ' potentially private field
						if subUserPrivacy then newStringData = "," ' group wide privacy requested
						if rsDB("personalPrivacy") then newStringData = "," ' individual participant privacy requested
					end if
							
					subSPSSstringOld = subSPSSstringOld & newStringData
				next
				
				'lbl_year field (goes after lbl_date field
				newStringData = "," & Year(rsDB("lbldate"))
				if demogOld(6,57) then ' potentially private field
					if subUserPrivacy then newStringData = "," ' group wide privacy requested
					if rsDB("personalPrivacy") then newStringData = "," ' individual participant privacy requested
				end if
				subSPSSstringOld = subSPSSstringOld & newStringData
				
				'new race fields 1-19
				'newRace, newRace1-19: i=38, 58-76; demog(0,i)=83, 103-121 (order) -- oldRace called race is at 82 for demog(0,i) and 37 for i
				'demog(1,i)=db col name; demog(2,i)=spss column name, demog(3,1)=value translation, demog(4,1)=col position, demog(5,1)=col width, demog(6,1)=private data
				for c = 58 to 76
					newStringData =  "," & validateField(rsDB(demogOld(1,c)),demogOld(3,c))
					if demogOld(6,c) then ' potentially private field
						if subUserPrivacy then newStringData = "," ' group wide privacy requested
						if rsDB("personalPrivacy") then newStringData = "," ' individual participant privacy requested
					end if
							
					subSPSSstringOld = subSPSSstringOld & newStringData
				next

				for c = 77 to demogOldCount-1 ' subtract 1 because the array starts at zero
					newStringData =  "," & validateField(rsDB(demogOld(1,c)),demogOld(3,c))
					if demogOld(6,c) then ' potentially private field
						if subUserPrivacy then newStringData = "," ' group wide privacy requested
						if rsDB("personalPrivacy") then newStringData = "," ' individual participant privacy requested
					end if
							
					subSPSSstringOld = subSPSSstringOld & newStringData
				next
				
'				+++++	Create an SPSS line (new format)
'				Load all fields from the db
'skip				subSPSSstring = ""
'				make array (6,x) 0=order, 1=cName, 2=spssCname, 3=valCode, 4=colPos, 5=colWidth, 6=privateData
'skip				for c = 0 to demogCount-1 ' subtract 1 because the array starts at zero, and 1 to ignore the 45 questions in the last field
		'			Response.Write("<br>c=" & c & ": order=" & demog(0,c) & ": demog(1,c)=" & demog(1,c) & " demog(2,c)=" & demog(2,c) & " demog(4,c)=" & demog(4,c))
		'			Response.Write("<br>demog(1," & c & ")=" & demog(1,c) & "; demog(3," & c & ")=" & demog(3,c))
'skip					newStringData =  "," & validateField(rsDB(demog(1,c)),demog(3,c))
'					if c = 3 then newStringData = ",000000" ' ID field, do not include ever
'skip					if demog(6,c) then ' potentially private field
'skip						if subUserPrivacy then newStringData = "," ' group wide privacy requested
'skip						if rsDB("personalPrivacy") then newStringData = "," ' individual participant privacy requested
'skip					end if		
						
'skip					subSPSSstring = subSPSSstring & newStringData
'skip				next
			
'				subSPSSstring = subSPSSstring & subStringQ ' Add 45q's to data string
'skip				subSPSSstring = mid(subSPSSstring,2) ' Remove starting comma from data string
								
'				response.write("text=" & subSPSSstringOld & "<br>")
				tsOld.WriteLine(subSPSSstringOld) ' Write results.asi file w/line feed
'skip				ts.WriteLine(subSPSSstring) ' Write results.asi file w/line feed
				
'				tCtr=tCtr+1
'				mCtr=mCtr+1
'				if tCtr < 250 then
'					response.write("rsdb=" & rowCtr & "<br>")
'					mCtr=mCtr
'				else
'					rsDB.MoveLast
'				end if
'				if mCtr > 300 then
'					response.write("mCtr stop<br>")
'					rsDB.MoveLast
'				end if
				rowCtr=rowCtr+1
				rsDB.MoveNext
			wend
			rsDB.Close
			Set rsDB = Nothing
			
		'	Response.Write("<br>subSPSSstringOld=" & subSPSSstringOld)
		'	Response.Write("<br>subSPSSstring=" & subSPSSstring)
			
			tsOld.close
			Set	fsOld = nothing
			Set fOld = nothing
			Set tsOld = nothing
			
			'ts.close
'skip			Set	fs = nothing
'skip			Set f = nothing
'skip			Set ts = nothing	
		
			Response.Write("<ul>")
		'	Response.Write("<li>The file <a href='http://assess.connectiveleadership.com/results/spss/" & subFileName & "' class='linkMed'>" & subFileName & "</a> has been created <font color='#009900'><b>successfully</b></font>.</li>" & chr(10))
		'	Response.Write("<li>The file <a href='http://assess.connectiveleadership.com/results/spss/_old" & subFileName & "' class='linkMed'>old_" & subFileName & "</a> has been created <font color='#009900'><b>successfully</b></font>.</li>" & chr(10))
		'	Response.Write("<li>The file <a href='" & getUrl & "results/spss/" & subFileName & "' class='linkMed'>" & subFileName & "</a> has been created <font color='#009900'><b>successfully</b></font>.<br>(New format file with Column Headings included)<br>&nbsp;</li>" & chr(10))
		'	if session("passAccess") then Response.Write("<li>The file <a href='" & getUrl & "results/spss/old_" & subFileName & "' class='linkMed'>old_" & subFileName & "</a> has been created <font color='#009900'><b>successfully</b></font>.<br>(Use with Old ASI template)<br>&nbsp;</li>" & chr(10))
'don't show new spss file because if isn't new anymore			Response.Write("<li>The file <a href='" & "../" & "results/spss/" & subFileName & "' class='linkMed'>" & subFileName & "</a> has been created <font color='#009900'><b>successfully</b></font>.<br>(New format file with Column Headings included)<br>&nbsp;</li>" & chr(10))
'rename old to standard since old becomes new			if session("passAccess") then Response.Write("<li>The file <a href='" & "../" & "results/spss/old_" & subFileName & "' class='linkMed'>old_" & subFileName & "</a> has been created <font color='#009900'><b>successfully</b></font>.<br>(Use with Old ASI template)<br>&nbsp;</li>" & chr(10))
			if session("passAccess") then Response.Write("<li>The file <a href='" & "../" & "results/spss/" & subFileName & "' class='linkMed'>" & subFileName & "</a> has been created <font color='#009900'><b>successfully</b></font>.<br>(Use with Old ASI template)<br>&nbsp;</li>" & chr(10))
			Response.Write("<li><b>Right Click</b> on the name of the successfully created file listed above then choose 'Save As' or 'Save Link As' to download and save the data file.<br>&nbsp;</li>" & chr(10))
			Response.Write("<li>Replace the .asi extension in the filename with .txt when saving<br>to save the raw data file as a regular text file.</li>" & chr(10))
			Response.Write("<li>The file is saved in the 'results/spss/' folder on the web server.</li>" & chr(10))
			if groupCodes = "9001" then 'factor analysis project  3/8/2002
				Response.Write("<li>" & subCount & " records are in this data file for the Factor Analysis group 9001.</li>" & chr(10))
				else
					Response.Write("<li>" & subCount & " records are in this data file " & fromGroups & ".</li>" & chr(10))
			end if
			Response.Write("</ul></td></tr>")
			
			else' no records
				Response.Write("<ul><li><font color='#990000'>No records for this group could be found.</font></li>" & chr(10))
				Response.Write("<li>Make sure that ASI's or OASI's exist for the group<br>you are attempting to make an SPSS file for.</li></ul><br>&nbsp;</td></tr>" & chr(10))

		end if'	not rsDB.EOF and not rsDB.BOF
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
