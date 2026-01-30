<!--#include virtual='/ssi/dbconn.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
'ALTER TABLE items ADD sortOrder int
'delete from userInvTmp
'delete from userInvTmpDet
'drop table demog
'drop table factorA
'drop table inventory_values
'drop table userInfo
'drop table contact

	sub userInvArchiveSub(groupCode)
		'archive userInv tables to keep them small in production
		'groupCode of 0 = all closed groups
		Server.ScriptTimeout = 3600 ' 1 hour timeout
		
		'Response.Write("<h2 align='center'>Archive User Inventory Tables.</h2>" )
		dim closedList, closedGrps, rsDBArch, rsDBArch2, sql
		Set rsDBArch = Server.CreateObject("ADODB.Recordset")' create recordset object
		Set rsDBArch2 = Server.CreateObject("ADODB.Recordset")' create recordset object

		'archive records for userInvTmp table of closed groups
		rCount=0
		nrCount=0
		archiveDt = FormatDateTime(DateAdd("ww",-1,Now()),vbShortDate)
		todayDt = FormatDateTime(Now(),vbShortDate) 
		if VarType(groupCode) = vbError or VarType(groupCode) = vbNull or VarType(groupCode) = vbEmpty or groupCode = 0 then groupCode=""
		groupCode = trim(groupCode & "")
		if groupCode <= "0" then groupCode=""
		closedList = ""

		'build list of all groups that are closed before or equal to today's date
'	sql = "select logID,groupCode,dateClosed from info where groupCode=" & groupCode & " order by groupCode" 'jwdel
'	rsDBArch.open sql, logConn,1,1 'jwdel
'	response.write "<br /><b><font color='orange'>Calling SQL in eof:bof: " & rsDBArch.eof & ", " & rsDBArch.bof & "</font></b>" ' 'jwdel
'	response.write "<br /><b><font color='orange'>Calling SQL in log,grp,date: " & rsDBArch("logID") & ", " & rsDBArch("groupCode") & ", " & rsDBArch("dateClosed") & "</font></b>" ' 'jwdel
'	rsDBArch.close 'jwdel
		if groupCode = "" then
			sql = "select groupCode from log.info where dateClosed <= '" & formatDate(todayDt) & "' order by groupCode"
		else
			sql = "select groupCode from log.info where dateClosed <= '" & formatDate(todayDt) & "' and groupCode=" & groupCode & " order by groupCode"
		end if
'		response.write "<br /><b><font color='orange'>Calling SQL in Inventory: " & sql & "</font></b>" ' 'jwdel
		rsDBArch.open sql, logConn,1,1
'		response.write "<br /><b><font color='orange'>Calling SQL in eof:bof: " & rsDBArch.eof & ", " & rsDBArch.bof & "</font></b>" ' 'jwdel
		while not rsDBArch.eof
			closedList = closedList & rsDBArch("groupCode") & ","
			rsDBArch.movenext
		wend
'		response.write "<br /><b><font color='orange'>closedListx: " & closedList & "</font></b>" 'jwdel
		rsDBArch.close
		closedList = closedList & ""
		if closedList <> "" then
			closedList = Left(closedList,len(closedList)-1) 'remove trailing comma
		end if
'		response.write "<br /><b><font color='orange'>closedList2: " & closedList & "</font></b>" 'jwdel
'response.end 'jwdel
		
		'archive all closed groups
		if closedList="" then closedList="-1" 'select nothing if no closed groups
		sql = "SELECT * FROM instruments.userInvTmp WHERE groupCode in (" & closedList & ") order by groupCode, dateAdded"
'		response.write "<br /><b><font color='orange'>Calling SQL in Inventory: " & sql & "</font></b>" 'jwdel
		rsDBArch.open sql, instConn,1,2
		while not rsDBArch.eof
			'check if archive on file or new
			sql = "SELECT TOP 1 * FROM userinv.userInvTmp WHERE p_id='" & rsDBArch("p_id") & "' order by dateAdded"
'			response.write "<br /><b><font color='orange'>Calling SQL in UserInv: " & sql & "</font></b>" 'jwdel
			rsDBArch2.open sql , userInvConn,1,3
			if not rsDBArch2.bof and not rsDBArch2.eof then 'update record
'				response.write "<br /><b><font color='orange'>Updating record in UserInv: " & rsDBArch("p_id") & "</font></b>" 'jwdel
				updateArchiveRecord rsDBArch,rsDBArch2
				rsDBArch2.update
				rCount = rCount + 1
			else 'new record
'				response.write "<br /><b><font color='orange'>Adding new record in UserInv: " & rsDBArch("p_id") & "</font></b>" 'jwdel
				rsDBArch2.AddNew
				rsDBArch2("p_id")=rsDBArch("p_id")
				updateArchiveRecord rsDBArch,rsDBArch2
				rsDBArch2.update
				nrCount = nrCount + 1
			end if
			rsDBArch2.close
				
			'delete original record
			rsDBArch.delete
			'get next record
			rsDBArch.movenext
		wend
		rsDBArch.close
		'Response.Write("<br />&nbsp;<br /><b>User Inventory Table Archived<br />Updated records=" & rCount & "<br />New records=" & nrCount & "</b>")

		'delete group detail, do not archive it
		if closedList="" then closedList="-1"
		rsDBArch.open "DELETE FROM instruments.userInvTmpDet WHERE groupCode in (" & closedList & ")",instConn,1,3
		'______________________________________________________________________________________________________________________
		'delete user inventory detail records prior or equal to today's date
'		rCount=0
'		nrCount=0
'		if rCount > 0 then userInvArchiveFunc = rCount
'		if nrCount > 0 then userInvArchiveFunc = nrCount

		'archive detail user invnetory records and then delete them
'	response.write "<br>" & Now 'jwdel
'		sql = "INSERT INTO userInvTmpDet.* " & _
'			" IN '" & userInvPath & "' " & _
'			" SELECT top 1 * " & _
'			" FROM userInvTmpDet IN '" & instPath & "'" & _
'			" WHERE dateUpdated <= #" & archiveDT & "# order by groupCode, dateAdded "
'		response.write "<br /><b><font color='orange'>Calling SQL in Detail Inventory: " & sql & "</font></b>" 'jwdel
'		DoCmd.RunSQL sql

		'delete user inventory detail records prior or equal to today's date
'		sql = "delete FROM userInvTmpDet WHERE dateUpdated <= #" & archiveDT & "#"
'		rsDBArch.open sql, instConn,3,2
'		while not rsDBArch.eof
'			'response.write "<br /><b><font color='orange'>Adding new record in UserInv: " & rsDBArch("p_id") & "</font></b>" 'jwdel
'			rsDBArch2.Open "userInvTmpDet", userInvConn, 1, 3
'			rsDBArch2.AddNew
'			rsDBArch2("p_id")=rsDBArch("p_id")
'			updateArchiveRecord rsDBArch,rsDBArch2
'			rsDBArch2("errorStatus")=rsDBArch("errorStatus")
'			rsDBArch2("referrerURL")=rsDBArch("referrerURL")
'			rsDBArch2("loginPID")=rsDBArch("loginPID")
'			rsDBArch2.update
'			nrCount = nrCount + 1
'			rsDBArch2.close

			'delete original record
'			rsDBArch.delete
			'get next record
'			rsDBArch.movenext
'		wend

'		rsDBArch.close
'		Response.Write("<br />&nbsp;<br /><b>User Inventory Detail Table Archived<br />New records=" & nrCount & "</b>")
'	response.write "<br>" & Now 'jwdel
'		if nrCount > 0 then userInvArchiveFunc = nrCount
		'end if

		Set rsDBArch = Nothing
		Set rsDBArch2 = Nothing

		'response.write("done")

	end sub 'userInvArchiveSub()
	
	sub userInvTmpDeleteStaticRecords
		'delete userInvTmp records that haven't done anything to complete section 1 of an inventory or the 1st section of an asset
		
		'select  dateupdated,lblversion,groupcode,invemail,invfirstname,invlastname,asset1, asset6,section2batch1,section2batch9,section1OK, section2OK,section2index,style9,section2  from userinvtmp where dateUpdated < DateAdd('d', -2, Date()) and (isnull(asset1) or asset1='') and section1OK <> true and (section2index = 0 or isnull(section2index)) and (isnull(invfirstname) or invfirstname='') and (isnull(invlastname) or invlastname='') and (isnull(style1) and isnull(style9))
		
		Set rsDBArch = Server.CreateObject("ADODB.Recordset")' create recordset object
		sql = "delete from instruments.userinvtmp where dateUpdated < DATE_ADD(curdate(),INTERVAL -2 DAY) and (isnull(asset1) or asset1='') and section1OK <> true and (section2index = 0 or isnull(section2index)) and (isnull(invfirstname) or invfirstname='') and (isnull(invlastname) or invlastname='') and (isnull(style1) and isnull(style9))"
		db="instruments"
		dbPath = Server.MapPath("/_private/" & db & ".mdb")
'		dbConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & dbPath & ";"
		dbConn = "Driver=" & sDriver & ";Server=" & sServer & ";Database=" & db & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"

		rsDBArch.open sql,dbConn,1,3

		db="UserInv"
		dbPath = Server.MapPath("/_private/" & db & ".mdb")
'		dbConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & dbPath & ";"
		dbConn = "Driver=" & sDriver & ";Server=" & sServer & ";Database=" & db & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"
		rsDBArch.open sql,dbConn,1,3

		Set rsDBArch = Nothing
	end sub 'userInvTmpDeleteStaticRecords

	sub userInvRestoreSub(groupCode)
		'restore userInv tables from groups that have been reopened
		Server.ScriptTimeout = 3600 ' 1 hour timeout
		
		'Response.Write("<h2 align='center'>Restore User Inventory Group - " & groupCode & ".</h2>" )
		dim closedList, closedGrps, rsDBArch, rsDBArch2, sql
		Set rsDBArch = Server.CreateObject("ADODB.Recordset")' create recordset object
		Set rsDBArch2 = Server.CreateObject("ADODB.Recordset")' create recordset object

		'archive records for userInvTmp table of closed groups
		rCount=0
		nrCount=0
		archiveDt = FormatDateTime(DateAdd("ww",-1,Now()),vbShortDate)
		todayDt = FormatDateTime(Now(),vbShortDate)
		
		'restore open group
		sql = "SELECT * FROM userinv.userInvTmp WHERE groupCode = " & groupCode & " order by dateAdded"
'		response.write "<br /><b><font color='orange'>Calling SQL to restore Inventory: " & sql & "</font></b>" 'jwdel
		rsDBArch.open sql, userInvConn,1,2
		while not rsDBArch.eof
			'check if archive on file or new
			sql = "SELECT TOP 1 * FROM instruments.userInvTmp WHERE p_id='" & rsDBArch("p_id") & "' order by dateAdded"
			'response.write "<br /><b><font color='orange'>Calling SQL in UserInv: " & sql & "</font></b>" 'jwdel
			rsDBArch2.open sql , instConn,1,3
			if not rsDBArch2.bof and not rsDBArch2.eof then 'update record
				'response.write "<br /><b><font color='orange'>Updating record in UserInv: " & rsDBArch("p_id") & "</font></b>" 'jwdel
				updateArchiveRecord rsDBArch,rsDBArch2
				rsDBArch2.update
				rCount = rCount + 1
			else 'new record
				'response.write "<br /><b><font color='orange'>Adding new record in UserInv: " & rsDBArch("p_id") & "</font></b>" 'jwdel
				rsDBArch2.AddNew
				rsDBArch2("p_id")=rsDBArch("p_id")
				updateArchiveRecord rsDBArch,rsDBArch2
				rsDBArch2.update
				nrCount = nrCount + 1
			end if
			rsDBArch2.close
				
			'delete original record
			rsDBArch.delete
			'get next record
			rsDBArch.movenext
		'rsDBArch.close
		wend
		'Response.Write("<br />&nbsp;<br /><b>User Inventory Group " & groupCode & " Restored<br />Updated records=" & rCount & "<br />New records=" & nrCount & "</b>")

		Set rsDBArch = Nothing
		Set rsDBArch2 = Nothing
	end sub 'userInvRestoreSub()
	
	function changeArchiveName(idLog) 'temporary function to change old ids to new ids
		'first part adds new primary keys from convert old primary keys
		Set rsDBArch = Server.CreateObject("ADODB.Recordset")' create recordset object
		Set rsDBArch2 = Server.CreateObject("ADODB.Recordset")' create recordset object

		'sql = "SELECT * FROM userInvTmp order by groupCode, dateAdded"
		sql = "SELECT * FROM userInvTmp where p_id <> invEmail & '_' & groupCode & '_' & lblVersion"		
		if idLog=1 then
			db="Instruments"
		else
			db="UserInv"
		end if
		dbPath = Server.MapPath("/_private/" & db & ".mdb")
'		dbConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & dbPath & ";"
		dbConn = "Driver=" & sDriver & ";Server=" & sServer & ";Database=" & db & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"
		rsDBArch.open sql,dbConn,3,1

		nrCount = 0
		while not rsDBArch.eof
			'check if archive already on file or new item
			if rsDBArch("invEmail")&"" <> "" and rsDBArch("groupCode")&"" <> "" & rsDBArch("lblVersion")&"" <> "" then
				origPID = rsDBArch("p_id")
				pid = rsDBArch("invEmail") & "_" & rsDBArch("groupCode") & "_" & rsDBArch("lblVersion")
				sql = "SELECT * FROM userInvTmp WHERE p_id='" & pid & "' order by dateAdded LIMIT 1"
				if idLog=1 then
					db="Instruments"
				else
					db="UserInv"
				end if
				dbPath = Server.MapPath("/_private/" & db & ".mdb")
'				dbConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & dbPath & ";"
				dbConn = "Driver=" & sDriver & ";Server=" & sServer & ";Database=" & db & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"
				rsDBArch2.open sql,dbConn,1,3

				if not rsDBArch2.bof and not rsDBArch2.eof then 'update record
					'do nothing with existing record
					rsDBArch2.close
				else 'new record
					rsDBArch2.AddNew
					rsDBArch2("p_id")=pid
					updateArchiveRecord rsDBArch,rsDBArch2
		'response.write "pid=" & pid & ", origpid=" & origPID & "<br>"
					rsDBArch2.update
					rsDBArch2.close
					nrCount = nrCount + 1
					
					'delete original record
					'rsDBArch.delete
				end if
			else
				'delete original record if not started with mandatory data
				'rsDBArch.delete
			end if
			'get next record
		response.flush
			rsDBArch.movenext
		wend
		rsDBArch.close
		changeArchiveName = nrCount

		Set rsDBArch = Nothing
		Set rsDBArch2 = Nothing
	response.write "changed records - " & nrCount & "<br>"
		
		'second part removes old primary keys - avoids record locking issue
		Set rsDBArch = Server.CreateObject("ADODB.Recordset")' create recordset object

		sql = "delete from userInvTmp where p_id <> invEmail & '_' & groupCode & '_' & lblVersion"
	response.write "deleting records<br>" & sql & "<br>"
	response.flush
		if idLog=1 then
			db="Instruments"
		else
			db="UserInv"
		end if
		dbPath = Server.MapPath("/_private/" & db & ".mdb")
'		dbConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & dbPath & ";"
		dbConn = "Driver=" & sDriver & ";Server=" & sServer & ";Database=" & db & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"
		rsDBArch.open sql,dbConn,1,3
		'rsDBArch.close

		Set rsDBArch = Nothing
	end function 'changeArchiveName
	
	sub updateArchiveRecord(rsDBArch,rsDBArch2)
		For Each field_fr In rsDBArch.fields
		        ' Get the matching field in the "to" table.
		        On Error Resume Next
		        Set field_to = rsDBArch2.fields(field_fr.Name)
			field_to.value=field_fr.value
		Next                                            
	end sub 'updateArchiveRecord()

	sub updateArchiveRecord_old(rsDBArch,rsDBArch2)
		rsDBArch2("p_userid")=rsDBArch("p_userid")
		rsDBArch2("p_password")=rsDBArch("p_password")
		rsDBArch2("dateAdded")=rsDBArch("dateAdded")
		rsDBArch2("dateUpdated")=rsDBArch("dateUpdated")
		rsDBArch2("asiID")=rsDBArch("asiID")
		rsDBArch2("groupCode")=rsDBArch("groupCode")
		rsDBArch2("groupName")=rsDBArch("groupName")
		rsDBArch2("lblStart")=rsDBArch("lblStart")
		rsDBArch2("focalPerson")=rsDBArch("focalPerson")
		rsDBArch2("groupTypeID")=rsDBArch("groupTypeID")
		rsDBArch2("invAge")=rsDBArch("invAge")
		rsDBArch2("section2index")=rsDBArch("section2index")
		rsDBArch2("resultsAccess")=rsDBArch("resultsAccess")
		rsDBArch2("asiAllowed")=rsDBArch("asiAllowed")
		rsDBArch2("oasiAllowed")=rsDBArch("oasiAllowed")
		rsDBArch2("aspAsiAllowed")=rsDBArch("aspAsiAllowed")
		rsDBArch2("aspOasiAllowed")=rsDBArch("aspOasiAllowed")
		rsDBArch2("assetAllowed")=rsDBArch("assetAllowed")
		rsDBArch2("assetTaskAllowed")=rsDBArch("assetTaskAllowed")
		rsDBArch2("assetPosAllowed")=rsDBArch("assetPosAllowed")
		rsDBArch2("asi360Allowed") = rsDBArch("asi360Allowed")
		rsDBArch2("aspAsi360Allowed") = rsDBArch("aspAsi360Allowed")
		
		rsDBArch2("webMasterAccess")=rsDBArch("webMasterAccess")
		rsDBArch2("adminAccess")=rsDBArch("adminAccess")
		rsDBArch2("section1OK")=rsDBArch("section1OK")
		rsDBArch2("section2OK")=rsDBArch("section2OK")
		rsDBArch2("orderSaved")=rsDBArch("orderSaved")
		rsDBArch2("section2")=rsDBArch("section2")
		rsDBArch2("invFirstName")=rsDBArch("invFirstName")
		rsDBArch2("invLastName")=rsDBArch("invLastName")
		rsDBArch2("focalPersonName")=rsDBArch("focalPersonName")
		rsDBArch2("invGender")=rsDBArch("invGender")
		rsDBArch2("v_language")=rsDBArch("v_language")
		rsDBArch2("lblVersion")=rsDBArch("lblVersion")
		rsDBArch2("invAddress")=rsDBArch("invAddress")
		rsDBArch2("invAddress2")=rsDBArch("invAddress2")
		rsDBArch2("invCity")=rsDBArch("invCity")
		rsDBArch2("invstate")=rsDBArch("invstate")
		rsDBArch2("invZip")=rsDBArch("invZip")
		rsDBArch2("invCountry")=rsDBArch("invCountry")
		rsDBArch2("invPhone")=rsDBArch("invPhone")
		rsDBArch2("invEmail")=rsDBArch("invEmail")
		rsDBArch2("invTitle")=rsDBArch("invTitle")
		rsDBArch2("relToFocalPerson1")=rsDBArch("relToFocalPerson1")
		rsDBArch2("relToFocalPerson2")=rsDBArch("relToFocalPerson2")
		rsDBArch2("relToFocalPerson3")=rsDBArch("relToFocalPerson3")
		rsDBArch2("relToFocalPerson4")=rsDBArch("relToFocalPerson4")
		rsDBArch2("relToFocalPerson5")=rsDBArch("relToFocalPerson5")
		rsDBArch2("asset1")=rsDBArch("asset1")
		rsDBArch2("asset2")=rsDBArch("asset2")
		rsDBArch2("asset3")=rsDBArch("asset3")
		rsDBArch2("asset4")=rsDBArch("asset4")
		rsDBArch2("asset5")=rsDBArch("asset5")
		rsDBArch2("asset6")=rsDBArch("asset6")
		rsDBArch2("section2batch1")=rsDBArch("section2batch1")
		rsDBArch2("section2batch2")=rsDBArch("section2batch2")
		rsDBArch2("section2batch3")=rsDBArch("section2batch3")
		rsDBArch2("section2batch4")=rsDBArch("section2batch4")
		rsDBArch2("section2batch5")=rsDBArch("section2batch5")
		rsDBArch2("section2batch6")=rsDBArch("section2batch6")
		rsDBArch2("section2batch7")=rsDBArch("section2batch7")
		rsDBArch2("section2batch8")=rsDBArch("section2batch8")
		rsDBArch2("section2batch9")=rsDBArch("section2batch9")
		rsDBArch2("activeRecord")=rsDBArch("activeRecord")
		rsDBArch2("lblDate")=rsDBArch("lblDate")
		rsDBArch2("lblTime")=rsDBArch("lblTime")
		rsDBArch2("lblLength")=rsDBArch("lblLength")
		rsDBArch2("sex")=rsDBArch("sex")
		rsDBArch2("age")=rsDBArch("age")
		rsDBArch2("citizenship")=rsDBArch("citizenship")
		rsDBArch2("race")=rsDBArch("race")
		rsDBArch2("race1")=rsDBArch("race1")
		rsDBArch2("race2")=rsDBArch("race2")
		rsDBArch2("race3")=rsDBArch("race3")
		rsDBArch2("race4")=rsDBArch("race4")
		rsDBArch2("race5")=rsDBArch("race5")
		rsDBArch2("race6")=rsDBArch("race6")
		rsDBArch2("marital_status")=rsDBArch("marital_status")
		rsDBArch2("MYRS")=rsDBArch("MYRS")
		rsDBArch2("children")=rsDBArch("children")
		rsDBArch2("v_ORDER")=rsDBArch("v_ORDER")
		rsDBArch2("SIBS")=rsDBArch("SIBS")
		rsDBArch2("completed_education")=rsDBArch("completed_education")
		rsDBArch2("highest_degree")=rsDBArch("highest_degree")
		rsDBArch2("other_degree")=rsDBArch("other_degree")
		rsDBArch2("degree_field")=rsDBArch("degree_field")
		rsDBArch2("degree_field_text")=rsDBArch("degree_field_text")
		rsDBArch2("MAJOR2")=rsDBArch("MAJOR2")
		rsDBArch2("student_status")=rsDBArch("student_status")
		rsDBArch2("work_history")=rsDBArch("work_history")
		rsDBArch2("part_time")=rsDBArch("part_time")
		rsDBArch2("full_time")=rsDBArch("full_time")
		rsDBArch2("employed_full_time")=rsDBArch("employed_full_time")
		rsDBArch2("retired")=rsDBArch("retired")
		rsDBArch2("employed_part_time")=rsDBArch("employed_part_time")
		rsDBArch2("homemaker_part_time")=rsDBArch("homemaker_part_time")
		rsDBArch2("unemployed")=rsDBArch("unemployed")
		rsDBArch2("homemaker_full_time")=rsDBArch("homemaker_full_time")
		rsDBArch2("volunteer")=rsDBArch("volunteer")
		rsDBArch2("level_within_work")=rsDBArch("level_within_work")
		rsDBArch2("other_level")=rsDBArch("other_level")
		rsDBArch2("years_at_present")=rsDBArch("years_at_present")
		rsDBArch2("current_occupation")=rsDBArch("current_occupation")
		rsDBArch2("current_occupation_text")=rsDBArch("current_occupation_text")
		rsDBArch2("current_job_title")=rsDBArch("current_job_title")
		rsDBArch2("employer_title")=rsDBArch("employer_title")
		rsDBArch2("employer_type")=rsDBArch("employer_type")
		rsDBArch2("other_employer")=rsDBArch("other_employer")
		rsDBArch2("naicsCode")=rsDBArch("naicsCode")
		rsDBArch2("employers_field")=rsDBArch("employers_field")
		rsDBArch2("employers_field_text")=rsDBArch("employers_field_text")
		rsDBArch2("TENURE")=rsDBArch("TENURE")
		rsDBArch2("currentCitizen")=rsDBArch("currentCitizen")
		rsDBArch2("MAJOR2_text")=rsDBArch("MAJOR2_text")
		rsDBArch2("citizenship_text")=rsDBArch("citizenship_text")
		rsDBArch2("newrace")=rsDBArch("newrace")
		rsDBArch2("newrace1")=rsDBArch("newrace1")
		rsDBArch2("newrace2")=rsDBArch("newrace2")
		rsDBArch2("newrace3")=rsDBArch("newrace3")
		rsDBArch2("newrace4")=rsDBArch("newrace4")
		rsDBArch2("newrace5")=rsDBArch("newrace5")
		rsDBArch2("newrace6")=rsDBArch("newrace6")
		rsDBArch2("newrace7")=rsDBArch("newrace7")
		rsDBArch2("newrace8")=rsDBArch("newrace8")
		rsDBArch2("newrace9")=rsDBArch("newrace9")
		rsDBArch2("newrace10")=rsDBArch("newrace10")
		rsDBArch2("newrace11")=rsDBArch("newrace11")
		rsDBArch2("newrace12")=rsDBArch("newrace12")
		rsDBArch2("newrace13")=rsDBArch("newrace13")
		rsDBArch2("newrace14")=rsDBArch("newrace14")
		rsDBArch2("newrace15")=rsDBArch("newrace15")
		rsDBArch2("newrace16")=rsDBArch("newrace16")
		rsDBArch2("newrace17")=rsDBArch("newrace17")
		rsDBArch2("newrace18")=rsDBArch("newrace18")
		rsDBArch2("newrace19")=rsDBArch("newrace19")
		rsDBArch2("newrace20")=rsDBArch("newrace20")
		rsDBArch2("evalType")=rsDBArch("evalType")
		rsDBArch2("q1")=rsDBArch("q1")
		rsDBArch2("q2")=rsDBArch("q2")
		rsDBArch2("q3")=rsDBArch("q3")
		rsDBArch2("q4")=rsDBArch("q4")
		rsDBArch2("q5")=rsDBArch("q5")
		rsDBArch2("q6")=rsDBArch("q6")
		rsDBArch2("q7")=rsDBArch("q7")
		rsDBArch2("q8")=rsDBArch("q8")
		rsDBArch2("q9")=rsDBArch("q9")
		rsDBArch2("q10")=rsDBArch("q10")
		rsDBArch2("q11")=rsDBArch("q11")
		rsDBArch2("q12")=rsDBArch("q12")
		rsDBArch2("q13")=rsDBArch("q13")
		rsDBArch2("q14")=rsDBArch("q14")
		rsDBArch2("q15")=rsDBArch("q15")
		rsDBArch2("q16")=rsDBArch("q16")
		rsDBArch2("q17")=rsDBArch("q17")
		rsDBArch2("q18")=rsDBArch("q18")
		rsDBArch2("q19")=rsDBArch("q19")
		rsDBArch2("q20")=rsDBArch("q20")
		rsDBArch2("q21")=rsDBArch("q21")
		rsDBArch2("q22")=rsDBArch("q22")
		rsDBArch2("q23")=rsDBArch("q23")
		rsDBArch2("q24")=rsDBArch("q24")
		rsDBArch2("q25")=rsDBArch("q25")
		rsDBArch2("q26")=rsDBArch("q26")
		rsDBArch2("q27")=rsDBArch("q27")
		rsDBArch2("q28")=rsDBArch("q28")
		rsDBArch2("q29")=rsDBArch("q29")
		rsDBArch2("q30")=rsDBArch("q30")
		rsDBArch2("q31")=rsDBArch("q31")
		rsDBArch2("q32")=rsDBArch("q32")
		rsDBArch2("q33")=rsDBArch("q33")
		rsDBArch2("q34")=rsDBArch("q34")
		rsDBArch2("q35")=rsDBArch("q35")
		rsDBArch2("q36")=rsDBArch("q36")
		rsDBArch2("q37")=rsDBArch("q37")
		rsDBArch2("q38")=rsDBArch("q38")
		rsDBArch2("q39")=rsDBArch("q39")
		rsDBArch2("q40")=rsDBArch("q40")
		rsDBArch2("q41")=rsDBArch("q41")
		rsDBArch2("q42")=rsDBArch("q42")
		rsDBArch2("q43")=rsDBArch("q43")
		rsDBArch2("q44")=rsDBArch("q44")
		rsDBArch2("q45")=rsDBArch("q45")
		rsDBArch2("style1")=rsDBArch("style1")
		rsDBArch2("style2")=rsDBArch("style2")
		rsDBArch2("style3")=rsDBArch("style3")
		rsDBArch2("style4")=rsDBArch("style4")
		rsDBArch2("style5")=rsDBArch("style5")
		rsDBArch2("style6")=rsDBArch("style6")
		rsDBArch2("style7")=rsDBArch("style7")
		rsDBArch2("style8")=rsDBArch("style8")
		rsDBArch2("style9")=rsDBArch("style9")
		rsDBArch2("cMean")=rsDBArch("cMean")
		rsDBArch2("whoEntered")=rsDBArch("whoEntered")
		rsDBArch2("CARD1")=rsDBArch("CARD1")
		rsDBArch2("assetRank")=rsDBArch("assetRank")
		rsDBArch2("assetComposite")=rsDBArch("assetComposite")
		rsDBArch2("UserIPAddress")=rsDBArch("UserIPAddress")
		rsDBArch2("browser")=rsDBArch("browser")
		rsDBArch2("groupLeader")=rsDBArch("groupLeader")
	end sub 'updateArchiveRecord_old()


%>

