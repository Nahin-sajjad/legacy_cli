<%
'	required to display foreign language characters in Unicode format
	CodePage = 65001
	Response.CharSet = "utf-8"

%>
<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	function createTmpInstrumentsTbls
		'create tables and fields for temporary instruments data to preserve
		'inventory scores and information if session variables timeout
		Dim dbTmpInstConn, connTmpInstDB, rsTmpInst, sql
		dbTmpInstConn = instConn
		set connTmpInstDB = server.CreateObject("ADODB.Connection")
		connTmpInstDB.Open dbTmpInstConn
		set rsTmpInst = server.CreateObject("ADODB.Recordset")
		on error resume next
'	sql = "DROP table userInvTmp"
'	rsTmpInst.Open sql,connTmpInstDB

		sql = "CREATE TABLE userInvTmp ("
		sql = sql & " p_id varchar(255) NOT NULL,"
		sql = sql & " p_userid varchar(255) NOT NULL,"
		sql = sql & " p_password varchar(255) NOT NULL,"
		sql = sql & " dateAdded datetime,"
		sql = sql & " dateUpdated datetime,"
		sql = sql & " asiID long,"
		sql = sql & " groupCode long,"
		sql = sql & " groupName varchar(255),"
		sql = sql & " groupLeader varchar(255),"
		sql = sql & " lblStart long,"
		sql = sql & " focalPerson int,"
		sql = sql & " groupTypeID int,"
		sql = sql & " invAge int,"
		sql = sql & " section2index int,"
		sql = sql & " resultsAccess YesNo,"
		sql = sql & " asiAllowed YesNo,"
		sql = sql & " oasiAllowed YesNo,"
		sql = sql & " assetAllowed YesNo,"
		sql = sql & " webMasterAccess YesNo,"
		sql = sql & " adminAccess YesNo,"
		sql = sql & " section1OK YesNo,"
		sql = sql & " section2OK YesNo,"
		sql = sql & " orderSaved YesNo," 'personalPrivacy
		sql = sql & " section2 varchar(255),"
		sql = sql & " invFirstName varchar(255),"
		sql = sql & " invLastName varchar(255),"
		sql = sql & " focalPersonName varchar(255),"
		sql = sql & " invGender varchar(10),"
		sql = sql & " v_language varchar(25),"
		sql = sql & " lblVersion varchar(255),"
		sql = sql & " invAddress varchar(255),"
		sql = sql & " invAddress2 varchar(255),"
		sql = sql & " invCity varchar(255),"
		sql = sql & " invState varchar(10),"
		sql = sql & " invZip varchar(10),"
		sql = sql & " invCountry varchar(10),"
		sql = sql & " invPhone varchar(255),"
		sql = sql & " invEmail varchar(255),"
		sql = sql & " invTitle varchar(255),"
		sql = sql & " aspAsiAllowed YesNo,"
		sql = sql & " aspOasiAllowed YesNo,"
		sql = sql & " asi360Allowed YesNo,"
		sql = sql & " aspAsi360Allowed YesNo,"
		sql = sql & " assetTaskAllowed YesNo,"
		sql = sql & " assetPosAllowed YesNo,"
		for i=1 to 5
			sql = sql & " relToFocalPerson" & i & " varchar(255),"
		next
		for i=1 to 6
			sql = sql & " asset" & i & " varchar(255),"
		next
		for i=1 to 9
			sql = sql & " section2batch" & i & " varchar(255),"
		next

		sql = sql & " activeRecord YesNo,"
		sql = sql & " lblDate datetime,"
		sql = sql & " lblTime datetime,"
		sql = sql & " lblLength int,"
		sql = sql & " sex int,"
		sql = sql & " age int,"
		sql = sql & " citizenship int,"
		sql = sql & " race int,"
		for i=1 to 6
			sql = sql & " race" & i & " YesNo,"
		next
		sql = sql & " marital_status int,"
		sql = sql & " MYRS int,"
		sql = sql & " children int,"
		sql = sql & " v_ORDER int,"
		sql = sql & " SIBS int,"
		sql = sql & " completed_education int,"
		sql = sql & " highest_degree int,"
		sql = sql & " other_degree varchar(40),"
		sql = sql & " degree_field int,"
		sql = sql & " degree_field_text varchar(40),"
		sql = sql & " MAJOR2 int,"
		sql = sql & " student_status int,"
		sql = sql & " work_history int,"
		sql = sql & " part_time int,"
		sql = sql & " full_time int,"
		sql = sql & " employed_full_time int,"
		sql = sql & " retired int,"
		sql = sql & " employed_part_time int,"
		sql = sql & " homemaker_part_time int,"
		sql = sql & " unemployed int,"
		sql = sql & " homemaker_full_time int,"
		sql = sql & " volunteer int,"
		sql = sql & " level_within_work int,"
		sql = sql & " other_level varchar(40),"
		sql = sql & " years_at_present int,"
		sql = sql & " current_occupation int,"
		sql = sql & " current_occupation_text varchar(50),"
		sql = sql & " current_job_title varchar(50),"
		sql = sql & " employer_title int,"
		sql = sql & " employer_type int,"
		sql = sql & " other_employer varchar(40),"
		sql = sql & " naicsCode long,"
		sql = sql & " employers_field int,"
		sql = sql & " employers_field_text varchar(50),"
		sql = sql & " TENURE int,"
		sql = sql & " currentCitizen int,"
		sql = sql & " MAJOR2_text varchar(50),"
		sql = sql & " citizenship_text varchar(40),"
		sql = sql & " newrace int,"
		for i=1 to 20
			sql = sql & " newrace" & i & " YesNo,"
		next
		sql = sql & " evalType int,"
		for i=1 to 45 'q1 - q45
			sql = sql & " q" & i & " int,"
		next
		for i=1 to 9
			sql = sql & " style" & i & " DOUBLE,"
		next
		sql = sql & " cMean DOUBLE,"
		sql = sql & " whoEntered varchar(50),"
		sql = sql & " CARD1 DOUBLE,"
		sql = sql & " assetRank int,"
		sql = sql & " assetComposite YesNo,"
		sql = sql & " UserIPAddress varchar(50),"
		sql = sql & " browser varchar(255),"
		sql = sql & " levelWithinUM YesNo,"
		sql = sql & " levelWithinMM YesNo,"
		sql = sql & " levelWithinFLS YesNo,"
		sql = sql & " levelWithinPNS YesNo,"
		sql = sql & " levelWithinSC YesNo,"
		sql = sql & " levelWithinOther YesNo,"
		sql = sql & " CONSTRAINT pk_userInvTmpID PRIMARY KEY (p_id)"
		sql = sql & " )"
		
'leave-commented-until-needed		rsTmpInst.Open sql,connTmpInstDB 'leave-commented-until-needed
		if err.number <> 0 then
			'Response.Write ("<br><font color=""red""><b>SQL: " & sql  & "<br>" & Err.Description & "</b></font></td></tr>") 'jwdel
		else
			'Response.Write( "<br>OK: " & createUniqueTmpInstID("user","pswd") ) 'jwdel
		end if
		rsTmpInst.Close
		Set rsTmpInst = Nothing
		connTmpInstDB.Close
		Set connTmpInstDB = Nothing
	end function
	
	function createUniqueTmpInstID()
		'create unique id for this user and save results
		Dim dbTmpInstConn, connTmpInstDB, rsTmpInst, sql, txt
		Dim UserIPAddress, UserBrowser, p_id
		UserIPAddress = Request.ServerVariables("HTTP_X_FORWARDED_FOR")
		If UserIPAddress = "" Then
		  UserIPAddress = Request.ServerVariables("REMOTE_ADDR")
		End If
		UserBrowser = Left(Request.ServerVariables("HTTP_USER_AGENT"),254)
'		txt = generateRandomString(4,8) & "" & userid & generateRandomString(2,3) & "" & password & ""  & generateRandomString(6,10) & ""
		dbTmpInstConn = instConn
		set connTmpInstDB = server.CreateObject("ADODB.Connection")
		connTmpInstDB.Open dbTmpInstConn
		set rsTmpInst = server.CreateObject("ADODB.Recordset")
		'on error resume next

		p_id=""
		userid=""
		password=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
			userid=session("invUserName")
			password=session("invPassWord")
		end if
		
'		do
'			Randomize
'			pbeg = generateRandomString(2,5) & "t"
'			ptime = Replace(Replace(Replace(now(),"M",generateRandomString(1,2) & ""),"P",generateRandomString(1,2) & ""),"A",generateRandomString(1,2) & "")
'			prnd1 = generateRandomString(6,12)
'			prnd2 = Rnd
'			prnd3 = generateRandomString(6,12)
'			prnd4 = f_invTmphex_sha1(txt)
'			prnd5 = Session.SessionID & UserIPAddress
'			p_id = Replace(Replace(Replace(Replace(Replace(Replace(pbeg & "" & ptime & "" & prnd1 & "" & prnd2 & "" & prnd3 & "" & prnd4 & "" & prnd5,"/","")," ",""),":",""),".",""),"?",""),"&","")
'			p_id = Replace(p_id,"E-",generateRandomString(16,32))
			'jw response.write "<br><b><font color='red'>ptime=" & ptime & ", prnd1=" & prnd1 & ", prnd2=" & prnd2 & ", prnd3=" & prnd3 & ", prnd4=" & prnd4 & ", prnd5=" & prnd5 & "<br>" & p_id & "</font></b>"

'			sql = "SELECT p_id FROM userInvTmp WHERE p_id=""" & p_id & """"
'			rsTmpInst.Open sql,instConn,1,3
'			dim alreadyOnFile
'			alreadyOnFile=0
'			if not rsTmpInst.BOF and not rsTmpInst.EOF then
'				alreadyOnFile=1
'			end if
'			rsTmpInst.Close
'		loop while alreadyOnFile=1
		
		sql = "SELECT  TOP 1 p_id FROM instruments.userInvTmp WHERE p_id='" & p_id & "'"
		rsTmpInst.Open sql,instConn,1,3
		if not rsTmpInst.BOF and not rsTmpInst.EOF then
			'already on file
			rsTmpInst.Close
		else
			rsTmpInst.Close
			rsTmpInst.Open "instruments.userInvTmp", instConn, 1, 3
			rsTmpInst.AddNew
			fillDefaultValueTinyInt(rsTmpInst)
			rsTmpInst("p_id") = p_id
			rsTmpInst("p_userid") = userid
			rsTmpInst("p_password") = password
			rsTmpInst("dateAdded") = setDateTimeForTSQL()
			rsTmpInst("dateUpdated") = setDateTimeForTSQL()

			rsTmpInst("UserIPAddress") = UserIPAddress
			rsTmpInst("browser") = UserBrowser
			rsTmpInst.Update 'create the new record
			rsTmpInst.Close
'			Set rsTmpInst = Nothing
		
			'initialize
			for i=1 to 5			
				session("relToFocalPerson" & i) =""
			next
			for i=1 to 6			
				session("asset" & i) = ""
			next
		end if
		
'		sql = "SELECT top 1 p_id FROM userInvTmpDet WHERE p_id=""" & p_id & """"
'		rsTmpInst.Open sql,instConn,1,3
'		if not rsTmpInst.BOF and not rsTmpInst.EOF then
'			'already on file
'			rsTmpInst.Close
'		else
'			'begin save detail session data
'			set rsTmpInst = server.CreateObject("ADODB.Recordset")
'			rsTmpInst.Close
'			rsTmpInst.Open "userInvTmpDet", instConn, 1, 3
'			rsTmpInst.AddNew
'			rsTmpInst("p_id") = p_id
'			rsTmpInst("p_userid") = userid
'			rsTmpInst("p_password") = password
'			rsTmpInst("dateAdded") = Now()
'			rsTmpInst("dateUpdated") = Now()		
'			rsTmpInst("UserIPAddress") = UserIPAddress
'			rsTmpInst("browser") = UserBrowser
'			rsTmpInst.Update 'create the new record
'			rsTmpInst.Close
'			'end save detail session data
'		end if
		Set rsTmpInst = Nothing

		connTmpInstDB.Close
		Set connTmpInstDB = Nothing
		
'		call saveTmpInstrumentsData() 'save the session variables
		createUniqueTmpInstID = p_id
	end function

	function updFinalTmpInstrumentsData(p_id, assetInv)
		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
		end if

		if not isNull(p_id) and p_id <> "" then
			'save final variables of inventory
			if session("asiID") > 0 then
				Dim dbTmpInstConn, connTmpInstDB, rsTmpInst, sql, sql2, rsTmpInst2
				dbTmpInstConn = instConn
				set connTmpInstDB = server.CreateObject("ADODB.Connection")
				connTmpInstDB.Open dbTmpInstConn
				set rsTmpInst = server.CreateObject("ADODB.Recordset")
				set rsTmpInst2 = server.CreateObject("ADODB.Recordset")
				'on error resume next

				sql = "SELECT TOP 1 * FROM instruments.userInvTmp WHERE p_id='" & p_id & "'" 'order by dateAdded" 
				rsTmpInst.Open sql,instConn,1,3
				if not rsTmpInst.BOF and not rsTmpInst.EOF then
					
					if assetInv then
						sql2 = "SELECT contact.*, userInfo.* FROM (asset.contact INNER JOIN asset.userInfo ON contact.ID = userInfo.ID) WHERE contact.ID=" & session("asiID")
						rsTmpInst2.Open sql2,assetConn,1,3
						if not rsTmpInst2.BOF and not rsTmpInst2.EOF then
							for i=1 to 9
								rsTmpInst("style" & i) = rsTmpInst2("style" & i)
							next
							rsTmpInst("cMean") = rsTmpInst2("cMean")
							rsTmpInst("activeRecord") = rsTmpInst2("activeRecord")
							rsTmpInst("lblDate") = rsTmpInst2("lblDate")
							rsTmpInst("lblTime") = rsTmpInst2("lblTime")
							rsTmpInst("lblLength") = rsTmpInst2("lblLength")
						end if
						rsTmpInst2.Close
						
					else
					
						sql2 = "select * from instruments.contact where id=" & session("asiID")
						rsTmpInst2.Open sql2,instConn,1,3
						if not rsTmpInst2.BOF and not rsTmpInst2.EOF then
							rsTmpInst("activeRecord") = rsTmpInst2("activeRecord")
							rsTmpInst("lblDate") = rsTmpInst2("lblDate")
							rsTmpInst("lblTime") = rsTmpInst2("lblTime")
							rsTmpInst("lblLength") = rsTmpInst2("lblLength")
						end if
						rsTmpInst2.Close
						
						sql2 = "select * from instruments.inventory_values where id=" & session("asiID")
						rsTmpInst2.Open sql2,instConn,1,3
						if not rsTmpInst2.BOF and not rsTmpInst2.EOF then
							for i=1 to 45
								rsTmpInst("q" & i) = rsTmpInst2("q" & i)
							next
						end if
						rsTmpInst2.Close
						
						sql2 = "select * from instruments.userinfo where id=" & session("asiID")
						rsTmpInst2.Open sql2,instConn,1,3
						if not rsTmpInst2.BOF and not rsTmpInst2.EOF then
							for i=1 to 9
								rsTmpInst("style" & i) = rsTmpInst2("style" & i)
							next
							rsTmpInst("cMean") = rsTmpInst2("cMean")
							rsTmpInst("whoEntered") = rsTmpInst2("whoEntered")
							rsTmpInst("CARD1") = rsTmpInst2("CARD1")
							rsTmpInst("assetRank") = rsTmpInst2("assetRank")
							rsTmpInst("assetComposite") = rsTmpInst2("assetComposite")
						end if
						rsTmpInst2.Close
						
						sql2 = "select * from instruments.demog where id=" & session("asiID")
						rsTmpInst2.Open sql2,instConn,1,3
						if not rsTmpInst2.BOF and not rsTmpInst2.EOF then
							rsTmpInst("sex") = rsTmpInst2("sex")
							rsTmpInst("age") = rsTmpInst2("age")
							rsTmpInst("citizenship") = rsTmpInst2("citizenship")
							rsTmpInst("race") = rsTmpInst2("race")
							for i=1 to 6
								rsTmpInst("race" & i) = rsTmpInst2("race" & i)
							next
							rsTmpInst("marital_status") = rsTmpInst2("marital_status")
							rsTmpInst("MYRS") = rsTmpInst2("MYRS")
							rsTmpInst("children") = rsTmpInst2("children")
							rsTmpInst("v_ORDER") = rsTmpInst2("ORDER")
							rsTmpInst("SIBS") = rsTmpInst2("SIBS")
							rsTmpInst("completed_education") = rsTmpInst2("completed_education")
							rsTmpInst("highest_degree") = rsTmpInst2("highest_degree")
							rsTmpInst("other_degree") = rsTmpInst2("other_degree")
							rsTmpInst("degree_field") = rsTmpInst2("degree_field")
							rsTmpInst("degree_field_text") = rsTmpInst2("degree_field_text")
							rsTmpInst("MAJOR2") = rsTmpInst2("MAJOR2")
							rsTmpInst("student_status") = rsTmpInst2("student_status")
							rsTmpInst("work_history") = rsTmpInst2("work_history")
							rsTmpInst("part_time") = rsTmpInst2("part_time")
							rsTmpInst("full_time") = rsTmpInst2("full_time")
							rsTmpInst("employed_full_time") = rsTmpInst2("employed_full_time")
							rsTmpInst("retired") = rsTmpInst2("retired")
							rsTmpInst("employed_part_time") = rsTmpInst2("employed_part_time")
							rsTmpInst("homemaker_part_time") = rsTmpInst2("homemaker_part_time")
							rsTmpInst("unemployed") = rsTmpInst2("unemployed")
							rsTmpInst("homemaker_full_time") = rsTmpInst2("homemaker_full_time")
							rsTmpInst("volunteer") = rsTmpInst2("volunteer")
							rsTmpInst("level_within_work") = rsTmpInst2("level_within_work")
							rsTmpInst("levelWithinUM") = rsTmpInst2("levelWithinUM")
							rsTmpInst("levelWithinMM") = rsTmpInst2("levelWithinMM")
							rsTmpInst("levelWithinFLS") = rsTmpInst2("levelWithinFLS")
							rsTmpInst("levelWithinPNS") = rsTmpInst2("levelWithinPNS")
							rsTmpInst("levelWithinSC") = rsTmpInst2("levelWithinSC")
							rsTmpInst("levelWithinOther") = rsTmpInst2("levelWithinOther")
							rsTmpInst("other_level") = rsTmpInst2("other_level")
							rsTmpInst("years_at_present") = rsTmpInst2("years_at_present")
							rsTmpInst("current_occupation") = rsTmpInst2("current_occupation")
							rsTmpInst("current_occupation_text") = rsTmpInst2("current_occupation_text")
							rsTmpInst("current_job_title") = rsTmpInst2("current_job_title")
							rsTmpInst("employer_type") = rsTmpInst2("employer_type")
							rsTmpInst("other_employer") = rsTmpInst2("other_employer")
							rsTmpInst("naicsCode") = rsTmpInst2("naicsCode")
							rsTmpInst("employers_field") = rsTmpInst2("employers_field")
							rsTmpInst("employers_field_text") = rsTmpInst2("employers_field_text")
							rsTmpInst("TENURE") = rsTmpInst2("TENURE")
							rsTmpInst("currentCitizen") = rsTmpInst2("currentCitizen")
							rsTmpInst("MAJOR2_text") = rsTmpInst2("MAJOR2_text")
							rsTmpInst("citizenship_text") = rsTmpInst2("citizenship_text")
							rsTmpInst("newrace") = rsTmpInst2("newrace")
							for i=1 to 20
								rsTmpInst("newrace" & i) = rsTmpInst2("newrace" & i)
							next
							rsTmpInst("evalType") = rsTmpInst2("evalType")
						end if
						rsTmpInst2.Close
					end if

					rsTmpInst("dateUpdated") = setDateTimeForTSQL()
			
					Dim UserIPAddress, UserBrowser
					UserIPAddress = Request.ServerVariables("HTTP_X_FORWARDED_FOR")
					If UserIPAddress = "" Then
					  UserIPAddress = Request.ServerVariables("REMOTE_ADDR")
					End If		
					UserBrowser = Left(Request.ServerVariables("HTTP_USER_AGENT"),254)
					rsTMpInst("UserIPAddress") = UserIPAddress
					rsTmpInst("browser") = UserBrowser
					rsTmpInst.Update
				else
					'cannot find p_uid record
					rsTmpInst.Close
					Set rsTmpInst = Nothing
					connTmpInstDB.Close
					Set connTmpInstDB = Nothing
					invMsg = "Error-Cannot locate p_uid in database in updFinal-Login email:" & session("invEmailChk")
					response.write "<br><font color='orange'>ttm1</font>"
					response.write "<br>p_id=" & p_id & ", echk=" & emailChk & ", echk2=" & session("invEmailChk") & ", pchk=" & session("invPIDChk")
					response.write "<br>desc=" & invMsg
					response.write "<br>PLEASE COPY THIS MESSAGE OR TAKE A SCREEN SHOT AND SEND IT TO THE CONNECTIVE LEADERSHIP TEAM":response.end 'jwdel
'					call saveTmpInstrumentsDataDetailError(p_id, UserIPAddress, UserBrowser, invMsg) 'save the session variables
				end if

				rsTmpInst.Close
				Set rsTmpInst = Nothing
				Set rsTmpInst2 = Nothing
				connTmpInstDB.Close
				Set connTmpInstDB = Nothing
			end if
		else
			'P_UID record is null
			invMsg = "Error-p_uid is null in updFinal-Login email:" & session("invEmailChk")
			response.write "<br><font color='orange'>ttm2</font>"
			response.write "<br>p_id=" & p_id & ", echk=" & emailChk & ", echk2=" & session("invEmailChk") & ", pchk=" & session("invPIDChk")
			response.write "<br>desc=" & invMsg
			response.write "<br>PLEASE COPY THIS MESSAGE OR TAKE A SCREEN SHOT AND SEND IT TO THE CONNECTIVE LEADERSHIP TEAM":response.end 'jwdel			
'			call saveTmpInstrumentsDataDetailError(p_id, UserIPAddress, UserBrowser, invMsg) 'save the session variables
		end if
	end function
	
	function saveTmpInstrumentsDataDetailError(p_id, UserIPAddress, UserBrowser, invMsg)
		'login or section 1 email has changed with the email saved in the p_id item
		exit function 'no more detail table
		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
		end if

'		Dim dbTmpInstConn, connTmpInstDB, rsTmpInst
'		dbTmpInstConn = instConn
'		set connTmpInstDB = server.CreateObject("ADODB.Connection")
'		connTmpInstDB.Open dbTmpInstConn
'		set rsTmpInst = server.CreateObject("ADODB.Recordset")

'		rsTmpInst.Open "userInvTmpDet", instConn, 1, 3
'		rsTmpInst.AddNew
'		p_id = p_id & ""
'		rsTmpInst("p_id") = p_id
'		rsTmpInst("dateAdded") = Now()
'		rsTmpInst("dateUpdated") = Now()		
'		rsTmpInst("UserIPAddress") = UserIPAddress
'		rsTmpInst("browser") = UserBrowser
'		rsTmpInst("invFirstName") = session("invFirstName")
'		rsTmpInst("invLastName") = session("invLastName")
'		rsTmpInst("groupName") = session("groupName")
'		rsTmpInst("groupLeader") = session("groupLeader")
'		rsTmpInst("groupCode") = session("groupCode")
'		rsTmpInst("groupTypeID") = session("groupTypeID")
'		rsTmpInst("webMasterAccess") = session("webMasterAccess")
'		rsTmpInst("adminAccess") = session("adminAccess")
'		rsTmpInst("v_language") = session("language")
'		rsTmpInst("lblVersion") = session("lblVersion")
'		rsTmpInst("section1OK") = session("section1OK")
'		rsTmpInst("section2OK") = session("section2OK")
'		rsTmpInst("section2") = session("section2")
'		rsTmpInst("invAddress") = session("invAddress")
'		rsTmpInst("invAddress2") = session("invAddress2")
'		rsTmpInst("invCity") = session("invCity")
'		rsTmpInst("invState") = session("invState")
'		rsTmpInst("invZip") = session("invZip")
'		rsTmpInst("invCountry") = session("invCountry")
'		rsTmpInst("invPhone") = session("invPhone")
'		rsTmpInst("invEmail") = trim(session("invEmail"))
'		rsTmpInst("invTitle") = session("invTitle")
'
'		rsTmpInst("errorStatus") = Left(invMsg,254)
'		rsTmpInst("referrerURL") = Left(Request.ServerVariables("HTTP_REFERER"),254)
'		rsTmpInst("loginPID") = session("invPIDChk")
'		rsTmpInst.Update 'create the new detail record
'
'		rsTmpInst.Close
'		Set rsTmpInst = Nothing
'		connTmpInstDB.Close
'		Set connTmpInstDB = Nothing
'
'		if p_id <> "" and trim(session("invEmailChk")) <> "" then
			Response.Redirect("../instruments/inventory_iderr.asp?l=ttm-" & p_id)
'		end if
	end function
	
	function saveTmpInstrumentsDataDetail(p_id, UserIPAddress, UserBrowser, invMsg)
		'login or section 1 email has changed with the email saved in the p_id item
		exit function 'no more detail table
'		if p_id <> "" and session("groupCode")="" and session("invEmail")="" then
'			emsg="group code and email session variables are null - calling restore"
'			response.write("<br>gc: " & session("groupCode") & ", num: " & isNumeric(session("groupCode")) & ", e: " & session("invEmail") & "<br>p: " & p_id & "<br>" & invMsg & "<br>" & emsg)
'			response.end
'			restoreTmpInstrumentsDataError emsg
'		end if

		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
		end if

'		Dim dbTmpInstConn, connTmpInstDB, rsTmpInst
'		dbTmpInstConn = instConn
'		set connTmpInstDB = server.CreateObject("ADODB.Connection")
'		connTmpInstDB.Open dbTmpInstConn
'		set rsTmpInst = server.CreateObject("ADODB.Recordset")
		
'		rsTmpInst.Open "userInvTmpDet", instConn, 1, 3
'		rsTmpInst.AddNew
'		on error resume next
'		rsTmpInst("p_id") = p_id
'		rsTmpInst("dateAdded") = Now()
'		rsTmpInst("resultsAccess") = session("resultsAccess")
'		rsTmpInst("asiID") = session("asiID")
'		rsTmpInst("focalPerson") = session("focalPerson")
'		rsTmpInst("focalPersonName") = session("focalPersonName")
'		rsTmpInst("invFirstName") = session("invFirstName")
'		rsTmpInst("invLastName") = session("invLastName")
'		rsTmpInst("invAge") = session("invAge")
'		rsTmpInst("invGender") = session("invGender")
'		rsTmpInst("asiAllowed") = session("asiAllowed")
'		rsTmpInst("oasiAllowed") = session("oasiAllowed")
'		rsTmpInst("assetAllowed") = session("assetAllowed")
'		rsTmpInst("assetTaskAllowed")= session("assetTaskAllowed")
'		rsTmpInst("assetPosAllowed")= session("assetPosAllowed")
'		rsTmpInst("aspAsiAllowed") = session("aspAsiAllowed")
'		rsTmpInst("aspOasiAllowed") = session("aspOasiAllowed")
'		rsTmpInst("asi360Allowed") = session("asi360Allowed")
'		rsTmpInst("aspAsi360Allowed") = session("aspAsi360Allowed")
'		rsTmpInst("resultsAccess") = session("resultsAccess")
'		rsTmpInst("groupName") = session("groupName")
'		rsTmpInst("groupLeader") = session("groupLeader")
'		if isNumeric(session("groupCode")) then
'			rsTmpInst("groupCode") = session("groupCode")
'		end if
'		if isNumeric(session("groupTypeID")) then
'			rsTmpInst("groupTypeID") = session("groupTypeID")
'		end if
'		rsTmpInst("webMasterAccess") = session("webMasterAccess")
'		rsTmpInst("adminAccess") = session("adminAccess")
'		rsTmpInst("v_language") = session("language")
'		rsTmpInst("lblVersion") = session("lblVersion")
'		rsTmpInst("section1OK") = session("section1OK")
'		rsTmpInst("section2OK") = session("section2OK")
'		rsTmpInst("section2") = session("section2")
'		rsTmpInst("invAddress") = session("invAddress")
'		rsTmpInst("invAddress2") = session("invAddress2")
'		rsTmpInst("invCity") = session("invCity")
'		rsTmpInst("invState") = session("invState")
'		rsTmpInst("invZip") = session("invZip")
'		rsTmpInst("invCountry") = session("invCountry")
'		rsTmpInst("invPhone") = session("invPhone")
'		rsTmpInst("invEmail") = trim(session("invEmail"))
'		rsTmpInst("invTitle") = session("invTitle")
'		for i=1 to 5
'			rsTmpInst("relToFocalPerson" & i) = session("relToFocalPerson" & i)
'		next
'		for i=1 to 6
'			rsTmpInst("asset" & i) = session("asset" & i)
'		next
'		rsTmpInst("lblStart") = session("lblStart")
'		rsTmpInst("section2index") = session("section2index")
'		k=0
'		for i=1 to 9
'			rsTmpInst("section2batch" & i) = session("section2batch" & i)
'			for j = 1 to len(session("section2batch" & i))
'				k=k+1
'				rsTmpInst("q" & k) = mid(session("section2batch" & i),j,1)
'			next
'		next
'		
'		rsTmpInst("orderSaved") = session("orderSaved")
'		rsTmpInst("dateUpdated") = Now()
'	
'		rsTMpInst("UserIPAddress") = UserIPAddress
'		rsTmpInst("browser") = UserBrowser
'
'		rsTmpInst("errorStatus") = Left(invMsg,254)
'		rsTmpInst("referrerURL") = Left(Request.ServerVariables("HTTP_REFERER"),254)
'		rsTmpInst("loginPID") = session("invPIDChk")
'		if err.number <> 0 then
'			response.write "<BR>Error occurred. No action taken.<br>Error number: " & err.number & "<br>Error description: " & err.description
'			invMsg = "Error-updating from detail session variables-Login email:" & session("invEmailChk")
'			response.write "<br><font color='orange'>ttm3</font>":response.end 'jwdel
'			call saveTmpInstrumentsDataDetailError(p_id, UserIPAddress, UserBrowser, invMsg) 'save the session variables
'			err.clear
'			on error goto 0
'			exit function
'		else
'			rsTmpInst.Update 'create the new detail record
'			rsTmpInst.Close
'			Set rsTmpInst = Nothing
'			connTmpInstDB.Close
'			Set connTmpInstDB = Nothing
'		end if

	end function
	
	function saveTmpInstrumentsData()
		Dim dbTmpInstConn, connTmpInstDB, rsTmpInst, sql, emailChk, invMsg
		Dim UserIPAddress, UserBrowser
		UserIPAddress = Request.ServerVariables("HTTP_X_FORWARDED_FOR")
		If UserIPAddress = "" Then
		  UserIPAddress = Request.ServerVariables("REMOTE_ADDR")
		End If		
		UserBrowser = Left(Request.ServerVariables("HTTP_USER_AGENT"),254)
		
		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
		end if
		'response.write "<br><font color='orange'>saveTmpInstr, p_id=" & p_id & "</font>":response.end 'jwdel

		if not isNull(p_id) and p_id <> "" then
			'save session variables to be restored 

			dbTmpInstConn = instConn
			set connTmpInstDB = server.CreateObject("ADODB.Connection")
			connTmpInstDB.Open dbTmpInstConn
			set rsTmpInst = server.CreateObject("ADODB.Recordset")
			'on error resume next

			sql = "SELECT TOP 1 * FROM instruments.userInvTmp WHERE p_id='" & p_id & "' " 'order by dateAdded"
			rsTmpInst.Open sql,instConn,1,3
			if not rsTmpInst.BOF and not rsTmpInst.EOF then
				'begin validate that the same email is being used
				if isNull(rsTmpInst("invEmail")) or trim(rsTmpInst("invEmail"))="" then
					emailChk = ""
				else
					emailChk = trim(rsTmpInst("invEmail") & "")
				end if
				if session("invPIDChk") <> "" then 'can only check email if session variables still active
					if LCase(session("invEmailChk")) <> LCase(emailChk) and LCase(session("invEmailChk")) <> LCase(session("invEmail")) then
						'login or section 1 email has changed with the email saved in the p_id item
						rsTmpInst.Close
						Set rsTmpInst = Nothing
						connTmpInstDB.Close
						Set connTmpInstDB = Nothing
						invMsg = "Error-ID Email in save-Login Email:" & session("invEmailChk") & ", doesn't match email field:" & emailChk
						response.write "<br><font color='orange'>ttm4</font>"
						response.write "<br>p_id=" & p_id & ", echk=" & emailChk & ", echk2=" & session("invEmailChk") & ", pchk=" & session("invPIDChk")
						response.write "<br>desc=" & invMsg
						response.write "<br>PLEASE COPY THIS MESSAGE OR TAKE A SCREEN SHOT AND SEND IT TO THE CONNECTIVE LEADERSHIP TEAM":response.end 'jwdel
'						call saveTmpInstrumentsDataDetailError(p_id, UserIPAddress, UserBrowser, invMsg) 'save the session variables
					end if
					if session("invPIDChk") <> p_id then
'						rsTmpInst.Close
'						Set rsTmpInst = Nothing
'						connTmpInstDB.Close
'						Set connTmpInstDB = Nothing
						'-------- should not need email test --------------

'						invMsg = "Error-p_id mismatch:" & p_id & ", login pid:" & session("invPIDChk") & " in save-Logon Email:" & session("invEmailChk")
'						response.write "<br><font color='orange'>ttm5</font>"
'						response.write "<br>p_id=" & p_id & ", echk=" & emailChk & ", echk2=" & session("invEmailChk") & ", pchk=" & session("invPIDChk")
'						response.write "<br>desc=" & invMsg
'						response.write "<br>PLEASE COPY THIS MESSAGE OR TAKE A SCREEN SHOT AND SEND IT TO THE CONNECTIVE LEADERSHIP TEAM":response.end 'jwdel
'						call saveTmpInstrumentsDataDetailError(p_id, UserIPAddress, UserBrowser, invMsg) 'save the session variables
					end if
				else
					'restore lost session variables
					session("invPIDChk") = p_id 'restore pid if session variable lost
					if session("invEmailChk") = "" then
						session("invEmailChk") = emailChk 'restore if session variable lost
					end if
					if session("invEmailChk") = "" then session("invEmailChk") = session("invEmail")
				end if
				'end validate that the same email is being used
			else
				'cannot find p_uid record
'				rsTmpInst.Close
'				Set rsTmpInst = Nothing
'				connTmpInstDB.Close
'				Set connTmpInstDB = Nothing
				'-------------------------- unable to find p_id message should not be needed -----------'
'				invMsg = "Error-Cannot locate p_uid (" & p_uid & ") in save-Login email:" & session("invEmailChk")
'				response.write "<br><font color='orange'>ttm6</font>"
'				response.write "<br>p_id=" & p_id & ", echk=" & emailChk & ", echk2=" & session("invEmailChk") & ", pchk=" & session("invPIDChk")
'				response.write "<br>desc=" & invMsg
'				response.write "<br>PLEASE COPY THIS MESSAGE OR TAKE A SCREEN SHOT AND SEND IT TO THE CONNECTIVE LEADERSHIP TEAM":response.end 'jwdel
'				call saveTmpInstrumentsDataDetailError(p_id, UserIPAddress, UserBrowser, invMsg) 'save the session variables
			end if

			dim instLinkedinEmailti, nofiledatati, rsDBLICont, rsDBLIInvVal, rsDBLIDemog, rdDBLIUserInfo
			dim contactIDti, demogIDti, inventory_valuesIDti, userInfoIDti
			nofiledatati = "0": contactIDti = 0: demogIDti = 0: inventory_valuesIDti = 0: userInfoIDti = 0
			instLinkedinEmailti = ""
			if not rsTmpInst.BOF and not rsTmpInst.EOF then
				if session("invPIDChk") <> "" and session("invPIDChk") = p_id then 'can only restore if active session variables
					on error resume next

					'get file data in case needed
					set rsDBLICont = Server.CreateObject("ADODB.Recordset")
					if session("invEmail")&"" <> "" then instLinkedinEmailti = session("invEmail") & ""
					if instLinkedinEmailti = "" and session("instLinkedinEmail")&"" <> "" then instLinkedinEmailti = session("instLinkedinEmail") & ""
					instLinkedinEmailti = session("instLinkedinEmail") & ""
					if instLinkedinEmailti <> "" and session("groupCode")&"" <> "" then
						SQL = "select * from contact where groupcode=" & session("groupCode") & " and email='" & instLinkedinEmailti & "'"
						rsDBLICont.Open SQL, instConn,0,1
						if not rsDBLICont.BOF and not rsDBLICont.EOF then 'record found, check rest of tables
							set rsDBLIInvVal = Server.CreateObject("ADODB.Recordset")
							set rsDBLIDemog = Server.CreateObject("ADODB.Recordset")
							set rdDBLIUserInfo = Server.CreateObject("ADODB.Recordset")
							contactIDti = rsDBLICont("id")
							SQL = "select * from demog where id = " & contactIDti
							rsDBLIDemog.Open SQL, instConn,0,1
							if not rsDBLIDemog.BOF and not rsDBLIDemog.EOF then 'record found, check rest of tables
								demogIDti = rsDBLIDemog("id")
								SQL = "select * from inventory_values  where id = " & contactIDti
								rsDBLIInvVal.Open SQL, instConn,0,1
								if not rsDBLIInvVal.BOF and not rsDBLIInvVal.EOF then 'record found, check rest of tables
									inventory_valuesIDti = rsDBLIInvVal("id")
									SQL = "select * from userInfo where id = " & contactIDti
									rdDBLIUserInfo.Open SQL, instConn,0,1
									if not rdDBLIUserInfo.BOF and not rdDBLIUserInfo.EOF then 'record found, check rest of tables
										userInfoIDti = rdDBLIUserInfo("id")
									end if
								end if
							end if
						end if
					end if
					if contactIDti = 0 and demogIDti = 0 and inventory_valuesIDti = 0 and userInfoIDti = 0 then nofiledatati = "1"

					'save and "restore" TI data
					rsTmpInst("resultsAccess") = session("resultsAccess")
					if contactIDti > 0 and ((session("asiID")&"")="" or session("asiID")=0) then session("asiID")=contactIDti
					rsTmpInst("asiID") = session("asiID")
					if session("focalPerson")=1 or session("aspfocalPerson")=1 then tstFocalPerson=1 else tstFocalPerson=0
					rsTmpInst("focalPerson") = tstFocalPerson
					rsTmpInst("focalPersonName") = session("focalPersonName")
					if contactIDti > 0 and (session("invFirstName")&"") = "" then session("invFirstName") = rsDBLICont("firstName")&""
					rsTmpInst("invFirstName") = ProtectSQL(session("invFirstName"))
					if contactIDti > 0 and (session("invLastName")&"") = "" then session("invLastName") = rsDBLICont("lastName")&""
					rsTmpInst("invLastName") = ProtectSQL(session("invLastName"))
					rsTmpInst("invAge") = session("invAge")
					rsTmpInst("invGender") = session("invGender")
					rsTmpInst("asiAllowed") = BoolToInt(session("asiAllowed"))
					rsTmpInst("oasiAllowed") = BoolToInt(session("oasiAllowed"))
					rsTmpInst("assetAllowed") = BoolToInt(session("assetAllowed"))
					rsTmpInst("assetTaskAllowed")= BoolToInt(session("assetTaskAllowed"))
					rsTmpInst("assetPosAllowed")= BoolToInt(session("assetPosAllowed"))
					rsTmpInst("aspAsiAllowed") = BoolToInt(session("aspAsiAllowed"))
					rsTmpInst("aspOasiAllowed") = BoolToInt(session("aspOasiAllowed"))
					rsTmpInst("asi360Allowed") = BoolToInt(session("asi360Allowed"))
					rsTmpInst("aspAsi360Allowed") = BoolToInt(session("aspAsi360Allowed"))
					rsTmpInst("resultsAccess") = BoolToInt(session("resultsAccess"))
					rsTmpInst("groupName") = session("groupName")
					rsTmpInst("groupLeader") = session("groupLeader")
'					rsTmpInst("groupCode") = session("groupCode")
'					rsTmpInst("groupTypeID") = session("groupTypeID")
					if isNumeric(session("groupCode")) then
						rsTmpInst("groupCode") = session("groupCode")
					end if
					if isNumeric(session("groupTypeID")) then
						rsTmpInst("groupTypeID") = session("groupTypeID")
					end if
					rsTmpInst("webMasterAccess") = BoolToInt(session("webMasterAccess"))
					rsTmpInst("adminAccess") = BoolToInt(session("adminAccess"))
					rsTmpInst("v_language") = session("language")
					rsTmpInst("lblVersion") = session("lblVersion")
					rsTmpInst("section1OK") = BoolToInt(session("section1OK"))
					rsTmpInst("section2OK") = BoolToInt(session("section2OK"))
					rsTmpInst("section2") = session("section2")
					if userInfoIDti > 0 and (session("invAddress")&"")="" then
						session("invAddress")=rdDBLIUserInfo("address")&""
					end if
					rsTmpInst("invAddress") = session("invAddress")
					if userInfoIDti > 0 and (session("invAddress2")&"")="" then
						session("invAddress2")=rdDBLIUserInfo("address2")&""
					end if
					rsTmpInst("invAddress2") = session("invAddress2")
					if userInfoIDti > 0 and (session("invCity")&"")="" then
						session("invCity")=rdDBLIUserInfo("city")&""
					end if
					rsTmpInst("invCity") = session("invCity")
					if userInfoIDti > 0 and (session("invState")&"")="" then
						session("invState")=rdDBLIUserInfo("state")&""
					end if
					rsTmpInst("invState") = session("invState")
					if userInfoIDti > 0 and (session("invZip")&"")="" then
						session("invZip")=rdDBLIUserInfo("zip")&""
					end if
					rsTmpInst("invZip") = session("invZip")
					if contactIDti > 0 and (session("invCountry")&"") = "" then session("invCountry") = rsDBLICont("ASIlanguage")
					rsTmpInst("invCountry") = session("invCountry")
					if userInfoIDti > 0 and (session("invPhone")&"")="" then
						session("invPhone")=rdDBLIUserInfo("phoneNum")&""
					end if
					rsTmpInst("invPhone") = session("invPhone")
					if contactIDti > 0 and (session("invEmail")&"") = "" then session("invEmail") = instLinkedinEmailti
					rsTmpInst("invEmail") = trim(session("invEmail"))
					rsTmpInst("invTitle") = session("invTitle")
					for i=1 to 5
						rsTmpInst("relToFocalPerson" & i) = session("relToFocalPerson" & i)
					next
					for i=1 to 6
						rsTmpInst("asset" & i) = session("asset" & i)
					next
					if contactIDti > 0 and (session("lblStart"))&"" = "" then session("lblStart") = Timer()
					rsTmpInst("lblStart") = session("lblStart")
					rsTmpInst("section2index") = session("section2index")
					dim tmpvalti, kti
					kti=0
					for i=1 to 9
						rsTmpInst("section2batch" & i) = session("section2batch" & i)
						for j = 1 to len(session("section2batch" & i)&"")
							kti=kti+1
							rsTmpInst("q" & kti) = mid(session("section2batch" & i),j,1)
							if inventory_valuesIDti > 0 and (rsTmpInst("q" & kti)&"") = "" then rsTmpInst("q" & kti) = rsDBLIInvVal("q" & kti):response.write "<br>inv val q" & kti & "=" & (rsDBLIInvVal("q" & kti)&"")
						next
						if inventory_valuesIDti > 0 and (rsTmpInst("section2batch" & i)&"") = "" then
							tmpvalti = ""
							for j = 1 to 5
							  tmpvalti = tmpvalti & (rsDBLIInvVal("q" & (j+((i-1)*5)))&"")
							next
							rsTmpInst("section2batch" & i) = tmpvalti
							rsTmpInst("section2") = (rsTmpInst("section2")&"") & tmpvalti
						end if
						if inventory_valuesIDti > 0 and (rsTmpInst("section2batch" & i)&"") <> "" then rsTmpInst("section2index") = i
					next
					if contactIDti > 0 then
						if (rsTmpInst("section1OK")&"") = "" or rsTmpInst("section1OK")=0 then
							if rsTmpInst("invFirstName") <> "" and rsTmpInst("invLastName") <> "" and rsTmpInst("invEmail") <> "" then
								rsTmpInst("section1OK") = 1
								session("section1OK") = 1
							end if
						end if
					end if
					if inventory_valuesIDti > 0 then
						if (rsTmpInst("section2OK")&"") = "" or rsTmpInst("section2OK")=0 then
							if (rsTmpInst("section2batch9")&"") <> "" and (rsTmpInst("q45")&"") <> "" then
								rsTmpInst("section2OK")=1
								session("section2OK") = 1
							end if
						end if
					end if
					
					if contactIDti > 0 then
						if (session("orderSaved")&"") = "" then
							session("orderSaved") = CBool(rsDBLICont("personalPrivacy"))
						end if
						if (rsTmpInst("activeRecord")&"") = "" or rsTmpInst("activeRecord")=0 then
							rsTmpInst("activeRecord") = 1 'rsDBLICont("activeRecord")
						end if
						if (rsTmpInst("lblDate")&"") = "" then rsTmpInst("lblDate") = rsDBLICont("lblDate")
						if (rsTmpInst("lblTime")&"") = "" then rsTmpInst("lblTime") = rsDBLICont("lblTime")
						if (rsTmpInst("lblLength")&"") = "" then rsTmpInst("lblLength") = rsDBLICont("lblLength")
						if demogIDti > 0 and (rsTmpInst("evalType")&"") = "" then
							rsTmpInst("evalType") = rsDBLIDemog("evalType")
						end if
						if userInfoIDti > 0 then
							if (rsTmpInst("whoEntered")&"")="" then
								rsTmpInst("whoEntered")=rdDBLIUserInfo("whoEntered")&""
							end if
							for i=1 to 9
								if (rsTmpInst("style" & i)&"")="" then rsTmpInst("style" & i) = rdDBLIUserInfo("style" & i)&""
							next
							if (rsTmpInst("cMean")&"")="" then rsTmpInst("cMean") = rdDBLIUserInfo("cMean")&""
						end if
					end if
					rsTmpInst("orderSaved") = BoolToInt(session("orderSaved"))
					rsTmpInst("dateUpdated") = Now()
				
					rsTMpInst("UserIPAddress") = UserIPAddress
					rsTmpInst("browser") = UserBrowser
'					if err.number <> 0 then
'						response.write "<BR>Error occurred. No action taken.<br>Error number: " & err.number & "<br>Error description: " & err.description
'						invMsg = "Error-updating from session variables-Login email:" & session("invEmailChk")
'						response.write "<br><font color='orange'>ttm7</font>"
'						response.write "<br>p_id=" & p_id & ", echk=" & emailChk & ", echk2=" & session("invEmailChk") & ", pchk=" & session("invPIDChk")
'						response.write "<br>desc=" & invMsg
'						response.write "<br>PLEASE COPY THIS MESSAGE OR TAKE A SCREEN SHOT AND SEND IT TO THE CONNECTIVE LEADERSHIP TEAM":response.end 'jwdel
'						err.clear
'						on error goto 0
'						exit function
'					else
						rsTmpInst.Update 'update the record
						rsTmpInst.Close
'response.write "<br>done with save":response.end 'jwdelrespend
'					end if
					if err.number <> 0 then
						esubj = "Connective Leadership Error-TTM7 Error Updating User Temp Inventory Data"
						emsg = "Date/Time: " & Now()
						emsg = emsg & "<BR>Error occurred. No action taken.<br>Error number: " & err.number & "<br>Error description: " & err.description
						emsg = emsg & "<br>Error-updating from session variables-Login email:" & session("invEmailChk")
						emsg = emsg & "<br><font color='orange'>ttm7</font>"
						emsg = emsg & "<br>p_id=" & p_id & ", echk=" & emailChk & ", echk2=" & session("invEmailChk") & ", pchk=" & session("invPIDChk")
						emsg = emsg & "<br>desc=" & invMsg
						err.clear
'						mail1="jw4results@gmail.com"
						mail2="michael.chiarchiaro@gmail.com"
'						call sendEmailTempInst(mail1,application("mainEmail"),esubj,emsg,0) ' ssi/functions_formatting
						call sendEmailTempInst(mail2,application("mainEmail"),esubj,emsg,0) ' ssi/functions_formatting
					end if
					on error goto 0
				end if
			end if
			if contactIDti > 0 then rsDBLICont.close
			if demogIDti > 0 then rsDBLIDemog.close: demogIDti = 0
			if inventory_valuesIDti > 0 then rsDBLIInvVal.close: inventory_valuesIDti = 0
			if userInfoIDti > 0 then rdDBLIUserInfo.close: userInfoIDti = 0
			set rsDBLICont = Nothing
			if contactIDti > 0 then set rsDBLIInvVal = Nothing
			if contactIDti > 0 then set rsDBLIDemog = Nothing
			if contactIDti > 0 then set rdDBLIUserInfo = Nothing
			contactIDti = 0

			Set rsTmpInst = Nothing
			connTmpInstDB.Close
			Set connTmpInstDB = Nothing

			invMsg = "Saving detail, no error in save-Login email:" & session("invEmailChk")
'			call saveTmpInstrumentsDataDetail(p_id, UserIPAddress, UserBrowser, invMsg) 'save the session variables in the detail table
		else
			'P_UID record is null
			invMsg = "Error-p_uid is null in save-Login email:" & session("invEmailChk")
'			response.write "<br><font color='orange'>ttm8</font>":response.end 'jwdel
'			call saveTmpInstrumentsDataDetailError(p_id, UserIPAddress, UserBrowser, invMsg) 'save the session variables
		end if
	end function
	
	function restoreTmpInstrumentsDataError(emsg)
		Dim UserIPAddress, UserBrowser, emailChk
		UserIPAddress = Request.ServerVariables("HTTP_X_FORWARDED_FOR")
		If UserIPAddress = "" Then
		  UserIPAddress = Request.ServerVariables("REMOTE_ADDR")
		End If		
		UserBrowser = Left(Request.ServerVariables("HTTP_USER_AGENT"),254)
		
		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
			invMsg = "Error: " & emsg & " in restoreError-Login email:" & session("invEmailChk")
'			call saveTmpInstrumentsDataDetail(p_id, UserIPAddress, UserBrowser, invMsg) 'save the session variables
		end if
		'restoreTmpInstrumentsData()
	end function

	function restoreTmpInstrumentsDemoData()
		Dim UserIPAddress, UserBrowser, emailChk
		UserIPAddress = Request.ServerVariables("HTTP_X_FORWARDED_FOR")
		If UserIPAddress = "" Then
		  UserIPAddress = Request.ServerVariables("REMOTE_ADDR")
		End If		
		UserBrowser = Left(Request.ServerVariables("HTTP_USER_AGENT"),254)
		
		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
		end if

		if not isNull(p_id) and p_id <> "" then
			'restore saved session demo variables
			Dim dbTmpInstConn, connTmpInstDB, rsTmpInst, sql
			dbTmpInstConn = instConn
			set connTmpInstDB = server.CreateObject("ADODB.Connection")
			connTmpInstDB.Open dbTmpInstConn
			set rsTmpInst = server.CreateObject("ADODB.Recordset")

			sql = "SELECT TOP 1 * FROM instruments.userInvTmp WHERE p_id='" & p_id & "' order by dateAdded"
			rsTmpInst.Open sql,instConn,1,3
			if not rsTmpInst.BOF and not rsTmpInst.EOF then
				if session("passLevel") = "assetResults" or session("passLevel") = "results" then
'login				session("resultsAccess") = rsTmpInst("resultsAccess")
'login				session("asiID") = rsTmpInst("asiID")
'login				session("invLastName") = rsTmpInst("invLastName")
				else
					session("invFirstName") = ReverseSQL(rsTmpInst("invFirstName"))&""
					session("invLastName")=ReverseSQL(rsTmpInst("invLastName"))
					session("invAge") = rsTmpInst("invAge")
					session("invGender") = rsTmpInst("invGender")
					session("asiID") = rsTmpInst("asiID")
				end if
			end if

			rsTmpInst.Close
			Set rsTmpInst = Nothing
			connTmpInstDB.Close
			Set connTmpInstDB = Nothing
		end if
	end function
	
	function restoreTmpInstrumentsData()
		Dim UserIPAddress, UserBrowser, emailChk
		UserIPAddress = Request.ServerVariables("HTTP_X_FORWARDED_FOR")
		If UserIPAddress = "" Then
		  UserIPAddress = Request.ServerVariables("REMOTE_ADDR")
		End If		
		UserBrowser = Left(Request.ServerVariables("HTTP_USER_AGENT"),254)
		
		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
		end if

		if not isNull(p_id) and p_id <> "" then
			'save detail session variables prior to restoring them to check for failures
'			invMsg = "Saving session variables prior to restore in restore-No error-Login email:" & session("invEmailChk")
'			call saveTmpInstrumentsDataDetail(p_id, UserIPAddress, UserBrowser, invMsg) 'save the session variables

			'restore saved session variables
			Dim dbTmpInstConn, connTmpInstDB, rsTmpInst, sql
			dbTmpInstConn = instConn
			set connTmpInstDB = server.CreateObject("ADODB.Connection")
			connTmpInstDB.Open dbTmpInstConn
			set rsTmpInst = server.CreateObject("ADODB.Recordset")
			'on error resume next

			sql = "SELECT TOP 1 * FROM instruments.userInvTmp WHERE p_id='" & p_id & "' order by dateAdded"
			rsTmpInst.Open sql,instConn,1,3
			if not rsTmpInst.BOF and not rsTmpInst.EOF then
				if session("passLevel") = "assetResults" or session("passLevel") = "results" then
'login				session("resultsAccess") = rsTmpInst("resultsAccess")
'login				session("asiID") = rsTmpInst("asiID")
'login				session("invLastName") = rsTmpInst("invLastName")
				else
'login				session("resultsAccess") = rsTmpInst("resultsAccess")
'login				session("asiID") = rsTmpInst("asiID")
'login				session("focalPerson") = rsTmpInst("focalPerson")
'login				session("focalPersonName") = rsTmpInst("focalPersonName")
'login				session("invFirstName") = rsTmpInst("invFirstName")
'login				session("invLastName")=rsTmpInst("invLastName")&""
'login				session("invAge") = rsTmpInst("invAge")
'login				session("invGender") = rsTmpInst("invGender")
'login				session("asiAllowed") = rsTmpInst("asiAllowed")
'login				session("oasiAllowed") = rsTmpInst("oasiAllowed")
'login				session("assetAllowed") = rsTmpInst("assetAllowed")
'login				session("assetTaskAllowed")=rsTmpInst("assetTaskAllowed")
'login				session("assetPosAllowed")=rsTmpInst("assetPosAllowed")
'login				session("aspAsiAllowed") = rsTmpInst("aspAsiAllowed")
'login				session("aspOasiAllowed") = rsTmpInst("aspOasiAllowed")
'login				session("asi360Allowed") = rsTmpInst("asi360Allowed")
'login				session("aspAsi360Allowed") = rsTmpInst("aspAsi360Allowed")
'login				session("groupCode") = rsTmpInst("groupCode")
'login				session("groupTypeID") = rsTmpInst("groupTypeID")
'login				session("groupName") = rsTmpInst("groupName")
'login				session("groupLeader") = rsTmpInst("groupLeader")
'login				session("webMasterAccess") = rsTmpInst("webMasterAccess")
'login				session("adminAccess") = rsTmpInst("adminAccess")
'info_group			session("invEmail") = trim(rsTmpInst("invEmail") & "")
'info_group			session("lblVersion") = rsTmpInst("lblVersion")
'login/info_group	session("language") = rsTmpInst("v_language")
				end if
				if isNull(rsTmpInst("section1OK")) then
					session("section1OK") = 0
				else
					session("section1OK") = CBool(rsTmpInst("section1OK"))
				end if

				if isNull(rsTmpInst("section2OK")) then
					session("section2OK") = 0
				else
					session("section2OK") = CBool(rsTmpInst("section2OK"))
				end if

				session("section2") = rsTmpInst("section2")
				session("invAddress") = rsTmpInst("invAddress")
				session("invAddress2") = rsTmpInst("invAddress2")
				session("invCity") = rsTmpInst("invCity")
				session("invState") = rsTmpInst("invState")
				session("invZip") = rsTmpInst("invZip")
				session("invCountry") = rsTmpInst("invCountry")
				session("invPhone") = rsTmpInst("invPhone")
				session("invTitle") = rsTmpInst("invTitle")	
				for i=1 to 5			
					session("relToFocalPerson" & i) = rsTmpInst("relToFocalPerson" & i)
				next
				for i=1 to 6			
					session("asset" & i) = rsTmpInst("asset" & i)
				next
				session("lblStart") = rsTmpInst("lblStart")
				session("section2index") = rsTmpInst("section2index")
				for i=1 to 9
					session("section2batch" & i) = rsTmpInst("section2batch" & i)
				next
				if isNull(rsTmpInst("orderSaved")) then session("orderSaved") = 0 else session("orderSaved") = CBool(rsTmpInst("orderSaved"))

				'restore lost session variables
				if session("invPIDChk") = "" then
					session("invPIDChk") = p_id 'restore pid if session variable lost
				end if
				if session("invEmailChk") = "" then session("invEmailChk") = session("invEmail")
'			else
				'cannot find p_uid record
'				rsTmpInst.Close
'				Set rsTmpInst = Nothing
'				connTmpInstDB.Close
'				Set connTmpInstDB = Nothing
'				invMsg = "Error-Cannot locate p_uid (" & p_uid & ") in restore-Login email:" & session("invEmailChk")
'				call saveTmpInstrumentsDataDetailError(p_id, UserIPAddress, UserBrowser, invMsg) 'save the session variables
			end if

			rsTmpInst.Close
			Set rsTmpInst = Nothing
			connTmpInstDB.Close
			Set connTmpInstDB = Nothing
'		else
			'P_UID record is null when restore called
'			invMsg = "Error-p_uid is null in restore-Login email:" & session("invEmailChk")
'			call saveTmpInstrumentsDataDetailError(p_id, UserIPAddress, UserBrowser, invMsg) 'save the session variables
		end if
	end function
	
	function replaceTmpInstrumentsData(p_id, p_id2)
		'replace p_id with another one -- user logs in and has already taken inventory
	end function
	
	function deleteTmpInstrumentsData(p_id)
		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
		end if

		if not isNull(p_id) and p_id <> "" then
		'delete p_id
		Dim dbTmpdInstConn, connTmpdInstDB, rsTmpdInst, sql
'		dbTmpdInstConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & instPath & ";"
		dbTmpdInstConn = instConn 
		set connTmpdInstDB = server.CreateObject("ADODB.Connection")
		connTmpdInstDB.Open dbTmpdInstConn
		set rsTmpdInst = server.CreateObject("ADODB.Recordset")

		sql = "delete from userInvTmp WHERE p_id=""" & p_id & """"
		rsTmpdInst.Open sql,instConn,1,3

		'rsTmpdInst.Close
		'Set rsTmpdInst = Nothing
		connTmpdInstDB.Close
		Set connTmpdInstDB = Nothing
		end if
	end function
	
	function invTmpChkSection1()
		'test if section 1 done
		Dim dbTmpInstConn, connTmpInstDB, rsTmpInst, sql
		dbTmpInstConn = instConn
		set connTmpInstDB = server.CreateObject("ADODB.Connection")
		connTmpInstDB.Open dbTmpInstConn
		set rsTmpInst = server.CreateObject("ADODB.Recordset")

		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
		end if

		if not isNull(p_id) and p_id <> "" then
			sql = "SELECT TOP 1 userInvTmp.section1OK FROM instruments.userInvTmp WHERE p_id='" & p_id & "'"
			rsTmpInst.Open sql,instConn,1,3
			if not rsTmpInst.BOF and not rsTmpInst.EOF then
'response.write "<br><b>sect1 found</b> " & sql
				if isNull(rsTmpInst("section1OK")) or rsTmpInst("section1OK") = 0 or rsTmpInst("section1OK") = "" then
				'if CBool(rsTmpInst("section1OK")) then
'response.write "<br><b>sect1 found = 1</b> " & sql
				'	invTmpChkSection1 = "1" 'section 1 done
					invTmpChkSection1 = "0" 'section 1 not done
				else
					'invTmpChkSection1 = "0" 'section 1 not done
					invTmpChkSection1 = "1" 'section 1 done
				end if
			else
'response.write "<br><b>sect1 not found</b> " & sql
				invTmpChkSection1 = "0" 'section 1 not done
			end if
			rsTmpInst.Close
			Set rsTmpInst = Nothing
			connTmpInstDB.Close
			Set connTmpInstDB = Nothing
		end if
	end function

	function invTmpChkFocalPersonStart(email)
		'test if a focal person has already completed section 1 one
		Dim dbTmpInstConn, connTmpInstDB, rsTmpInst, sql
		dbTmpInstConn = instConn
		set connTmpInstDB = server.CreateObject("ADODB.Connection")
		connTmpInstDB.Open dbTmpInstConn
		set rsTmpInst = server.CreateObject("ADODB.Recordset")

		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
			p_idf="%_" & session("groupCode") & "_" & session("lblVersion")
		end if

		if not isNull(p_id) and p_id <> "" then
			sql = "SELECT invEmail,p_id FROM instruments.userInvTmp WHERE p_id like '" & p_idf & "' and focalPerson=1 order by dateUpdated"
			sqlfd = "" 'initialize
			rsTmpInst.Open sql,instConn,1,3
			if not rsTmpInst.BOF and not rsTmpInst.EOF then 'lbl version and group code on file
				do while not rsTmpInst.BOF and not rsTmpInst.EOF
					if not isnull(rsTmpInst("invEmail")) and rsTmpInst("invEmail") <> "" then
						if rsTmpInst("invEmail") = session("invEmail") then 'section 1 started by this user
							invTmpChkFocalPersonStart = "1" 'section 1 started by this focal person
						else
							invTmpChkFocalPersonStart = "-1" 'section 1 started by another focal person
							sqlfd = "delete FROM instruments.userInvTmp WHERE p_id='" & p_id & "' and focalPerson=1" 'delete invalid focalPerson record
						end if
						exit do
					else 'no email, no focal person on file
						invTmpChkFocalPersonStart = "0" 'section 1 not started by any focal person
					end if
					rsTmpInst.MoveNext
				loop
				rsTmpInst.Close
				if sqlfd <> "" then 'delete invalid focalPerson records
					rsTmpInst.Open sqlfd,instConn,1,3 'delete invalid focalPerson records
				end if
			else 'lbl version and group code not on file
				invTmpChkFocalPersonStart = "0" 'section 1 not started by any focal person
			end if

			Set rsTmpInst = Nothing
			connTmpInstDB.Close
			Set connTmpInstDB = Nothing
		else
			invTmpChkFocalPersonStart = "0" 'error condition, no p_id information
		end if
	end function
	
	function invTmpChkFocalPerson(email)
		'test if a focal person has already completed section 1 one
		Dim dbTmpInstConn, connTmpInstDB, rsTmpInst, sql
		dbTmpInstConn = instConn
		set connTmpInstDB = server.CreateObject("ADODB.Connection")
		connTmpInstDB.Open dbTmpInstConn
		set rsTmpInst = server.CreateObject("ADODB.Recordset")

		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
			p_idf="%_" & session("groupCode") & "_" & session("lblVersion")
		end if

		if not isNull(p_id) and p_id <> "" then
			sql = "SELECT section1OK, invEmail FROM instruments.userInvTmp WHERE p_id like '" & p_idf & "' and focalPerson=1 order by dateUpdated"
			sqlfd = "" 'initialize
			rsTmpInst.Open sql,instConn,1,3
			if not rsTmpInst.BOF and not rsTmpInst.EOF then
				do while not rsTmpInst.BOF and not rsTmpInst.EOF
					if CBool(rsTmpInst("section1OK")) then 'section 1 completed
						if not isnull(rsTmpInst("invEmail")) and rsTmpInst("invEmail") <> "" then
							if email = rsTmpInst("invEmail") then
								invTmpChkFocalPerson = "1" 'section 1 completed by this focal person
							else
								invTmpChkFocalPerson = "-1" 'section 1 completed by another focal person
								sqlfd = "delete FROM instruments.userInvTmp WHERE p_id='" & p_id & "' and focalPerson=1" 'delete invalid focalPerson record
							end if
							exit do
						else
							invTmpChkFocalPerson = "-1" 'no email: section 1 completed, but no focal person email - error
						end if
					else
						invTmpChkFocalPerson = "0" 'no focal person completed section 1 yet
					end if
					rsTmpInst.MoveNext
				loop
				rsTmpInst.Close
				if sqlfd <> "" then 'delete invalid focalPerson records
					rsTmpInst.Open sqlfd,instConn,1,3 'delete invalid focalPerson records
				end if
			else
				invTmpChkFocalPerson = "0" 'no email: no focal person completed section 1 yet
			end if
			Set rsTmpInst = Nothing
			connTmpInstDB.Close
			Set connTmpInstDB = Nothing
		else
			invTmpChkFocalPerson = "0" 'error condition, no p_id information
		end if
	end function

	function invTmpChkSection2and3()
		'check if done without redirecting
		invTmpChkSection2and3=0
		dim tmpinvTmpChkSection2and3, invDateTimeCompleted
		tmpinvTmpChkSection2and3=0
		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
		end if
		if not isNull(p_id) and p_id <> "" then
			'check if user already took inventory and completed sections 2 and 3
			tmpinvTmpChkSection2and3=1
			Dim dbTmpInstConn, connTmpInstDB, rsTmpInst, rsTmpInst2, rsTmpInst3, sql
			dim firstPID, deletedPIDs, rsTmpInstd, delList(), dpid
			dbTmpInstConn = instConn
			set connTmpInstDB = server.CreateObject("ADODB.Connection")
			connTmpInstDB.Open dbTmpInstConn
			set rsTmpInst = server.CreateObject("ADODB.Recordset")
			set rsTmpInst2 = server.CreateObject("ADODB.Recordset")
			set rsTmpInst3 = server.CreateObject("ADODB.Recordset")

			'sql = "select top 1 p_id, section2, style9, dateupdated, completed_education, MAJOR2 from userInvTmp where p_id=""" & p_id & """"
			sql = "select TOP 1 uit.p_id, uit.section2, uit.style9, ui.invDateTimeCompleted, uit.completed_education, uit.MAJOR2, c.lblDate, c.lblTime FROM ((instruments.contact c INNER JOIN instruments.demog d ON c.ID = d.ID)"
			sql = sql & " INNER JOIN instruments.userInfo ui ON c.ID = ui.ID) inner join instruments.userinvtmp uit on c.groupcode =uit.groupcode and c.email=uit.invemail and c.lblversion=uit.lblversion"
			sql = sql & " where uit.p_id  = '" & p_id & "'"
			
			rsTmpInst.Open sql,instConn,1,3
			if not rsTmpInst.BOF and not rsTmpInst.EOF then
				if isNull(rsTmpInst("section2")) or rsTmpInst("section2") = "" or isNull(rsTmpInst("style9")) or rsTmpInst("style9") = "" or isNull(rsTmpInst("completed_education")) or rsTmpInst("completed_education") = "" or isNull(rsTmpInst("MAJOR2")) or rsTmpInst("MAJOR2") = "" then
					'has not completed section 2 or section 3
					tmpinvTmpChkSection2and3=2
				else
					'has completed section 2 and section 3
					'if isNull(rsTmpInst("invDateTimeCompleted")) then invDateTimeCompleted=Now() else invDateTimeCompleted=rsTmpInst("invDateTimeCompleted")
					if isNull(rsTmpInst("invDateTimeCompleted")) then
						invDateTimeCompleted=Now()
					else
						invDateTimeCompleted=formatDateTime(rsTmpInst("lblDate"), vbShortDate) & " " & time24(rsTmpInst("lblTime"))
					end if
					invTmpChkSection2and3=invDateTimeCompleted 'date finished
					invTmpChkSection2and3DateTime=invDateTimeCompleted 'date/time finished
					tmpinvTmpChkSection2and3=3
				end if
			end if
		end if
		if tmpinvTmpChkSection2and3 <> 3 then
			sql = "SELECT contact.ID, userInfo.style9, demog.completed_education, demog.major2, contact.lblDate, contact.lblTime FROM (instruments.contact INNER JOIN instruments.demog ON contact.ID = demog.ID) INNER JOIN instruments.userInfo ON contact.ID = userInfo.ID WHERE contact.groupCode=" & session("groupCode") & " and contact.email='" & session("invEmail") & "' and contact.lblversion='" & session("lblVersion") & "'"
			rsTmpInst2.Open sql,instConn,1,3
			if not rsTmpInst2.BOF and not rsTmpInst2.EOF then
				'onfile
				sql = "select TOP 1 q45 from instruments.inventory_values where id=" & rsTmpInst2("ID")
				rsTmpInst3.Open sql,instConn,1,3
				if rsTmpInst3.BOF or rsTmpInst3.EOF or isNull(rsTmpInst3("q45")) or rsTmpInst3("q45") = "" or isNull(rsTmpInst2("style9")) or rsTmpInst2("style9") = "" then
					'has not completed section 2 or section 3
					tmpinvTmpChkSection2and3=2
				else
					'has completed section 2 and section 3
					if isNull(rsTmpInst2("lblDate")) then invDateTimeCompleted=Now() else invDateTimeCompleted=rsTmpInst2("lblDate")
					invTmpChkSection2and3=DateValue(invDateTimeCompleted) & " " & TimeValue(rsTmpInst2("lblTime")) 'date finished
					'invTimeCompleted=TimeValue(rsTmpInst2("lblTime")) 'date finished
					tmpinvTmpChkSection2and3=3
				end if
			end if
		end if
		session("tmpresult") = tmpinvTmpChkSection2and3
	end function
	
	function invTmpInstrumentsTaken()
		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
		end if

		if not isNull(p_id) and p_id <> "" then
			'check if user already took inventory and completed sections 2 and 3
			Dim dbTmpInstConn, connTmpInstDB, rsTmpInst, sql
			dim firstPID, deletedPIDs, rsTmpInstd, delList(), dpid
			dbTmpInstConn = instConn
			set connTmpInstDB = server.CreateObject("ADODB.Connection")
			connTmpInstDB.Open dbTmpInstConn
			set rsTmpInst = server.CreateObject("ADODB.Recordset")

			sql = "select TOP 1 p_id, section2, style9, completed_education, MAJOR2 from instruments.userInvTmp where p_id='" & p_id & "'"
			rsTmpInst.Open sql,instConn,1,3
			if not rsTmpInst.BOF and not rsTmpInst.EOF then
				'onfile
'				if isNull(rsTmpInst("section2")) or rsTmpInst("section2") = "" or isNull(rsTmpInst("style9")) or rsTmpInst("style9") = "" or isNull(rsTmpInst("completed_education")) or rsTmpInst("completed_education") = "" or isNull(rsTmpInst("MAJOR2")) or rsTmpInst("MAJOR2") = "" then
				if isNull(rsTmpInst("section2")) or rsTmpInst("section2") = "" or isNull(rsTmpInst("style9")) or rsTmpInst("style9") = "" then
					'has not completed section 2 or section 3
					invTmpInstrumentsTaken = false
					'session("redirectedInventory")=1
					session("invPIDChk") = p_id 'restore original login pid on duplicate email
					if not session("fromSection1") = 1 then
						S1OK = invTmpChkSection1() 'check if section 1 one
						if S1OK <> "1" then
							Response.Redirect("../instruments/section1.asp?userSex=" & session("saveUserSex") & "&pp=" & session("savePersonalPrivacy") & "&rs=1")
						end if
					'else
					'	session("fromSection1") = 0
					end if
				else
					'onfile - took inventory and completed sections 2 and 3
					invTmpInstrumentsTaken = true
					session("redirectedInventory")=1
					session("invPIDChk") = p_id 'restore original login pid on duplicate email
				end if
			else
				'not onfile
				invTmpInstrumentsTaken = false
			end if

			rsTmpInst.Close
			Set rsTmpInst = Nothing
			connTmpInstDB.Close
			Set connTmpInstDB = Nothing
		end if
	end function
	
	function invTmpIinstrumentsSect2Taken()
		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
			grpcode=session("groupCode")
			email=session("invEmail")
			lblVersion=session("lblVersion")
		else
			emsg="instrS2Taken-gc=" & grpcode & "" & ", em=" & email & "" & ", lbl=" & lblVersion & ""
			call restoreTmpInstrumentsDataError(emsg)
		end if

		if not isNull(p_id) and p_id <> "" then
			'check if user already took inventory and completed section 2
			Dim dbTmpInstConn, connTmpInstDB, rsTmpInst, rsTmpInst3, sql
			dbTmpInstConn = instConn
			set connTmpInstDB = server.CreateObject("ADODB.Connection")
			connTmpInstDB.Open dbTmpInstConn
			set rsTmpInst = server.CreateObject("ADODB.Recordset")
'			set rsTmpInst2 = server.CreateObject("ADODB.Recordset")
			set rsTmpInst3 = server.CreateObject("ADODB.Recordset")

			sql = "select TOP 1 q45 from instruments.userInvTmp where p_id='" & p_id & "'"
			rsTmpInst.Open sql,instConn,1,3
			if not rsTmpInst.BOF and not rsTmpInst.EOF then
				'onfile
				if isNull(rsTmpInst("q45")) or rsTmpInst("q45") = "" then
'response.write "<br>q45 null" 'jwdelrespend
					'hasn't completed section 2
					invTmpIinstrumentsSect2Taken = false
				else
					'onfile
					invTmpIinstrumentsSect2Taken = true
'response.write "<br>rsTmpInst11 true" 'jwdelrespend
				end if
				rsTmpInst.close
			else
				'not onfile
				invTmpIinstrumentsSect2Taken = false
			end if
			set rsTmpInst = nothing
'if not invTmpIinstrumentsSect2Taken then response.write "no invTmpIinstrumentsSect2Taken"
			if not invTmpIinstrumentsSect2Taken then
				sql = "SELECT c.ID,iv.q45 from instruments.contact c inner join instruments.inventory_values iv on c.ID = iv.ID where c.email='" & session("invEmail") & "' and c.lblVersion='" & session("lblVersion") & "' and c.groupCode=" & session("groupCode")
'response.write "<br><b>grps display2</b> " & sql 'jw
				rsTmpInst3.Open sql,instConn,1,3
				if not rsTmpInst3.BOF and not rsTmpInst3.EOF then
'					sql = "select q45 from inventory_values where id=" & rsTmpInst3("ID") & " limit 1"
'response.write "<br><b>grps display2b</b> " & sql:response.end 'jw
'					rsTmpInst2.Open sql,instConn,1,3
'					if not rsTmpInst2.BOF and not rsTmpInst2.EOF then
						'onfile
'if invTmpIinstrumentsSect2Taken then response.write "<br>sect2taken22" else response.write "<br>sect2not22" 'jwdelrespend
'if isNull(rsTmpInst3("q45")) then response.write "<br>q4533 is null" 'jwdelrespend
'if rsTmpInst3("q45") = "" then response.write "<br>q4533 is dq" 'jwdelrespend
'response.write "<br>q4533 value = " & rsTmpInst3("q45")&"" 'jwdelrespend
						if isNull(rsTmpInst3("q45")) or rsTmpInst3("q45") = ""  then
'response.write "<br>q455 null" 'jwdelrespend
							'hasn't completed section 2
							invTmpIinstrumentsSect2Taken = false
						else
							'onfile
							invTmpIinstrumentsSect2Taken = true
'response.write "<br>rsTmpInst33 true" 'jwdelrespend
						end if
'					else
'						invTmpIinstrumentsSect2Taken = false
'					end 
					rsTmpInst3.close
				else
					'not onfile
					invTmpIinstrumentsSect2Taken = false
				end if
			end if
'if invTmpIinstrumentsSect2Taken then response.write "<br>sect2taken" else response.write "<br>sect2not" 'jwdelrespend
			set rsTmpInst3 = nothing
		end if
'response.write "<br><b>grps display3</b> ":response.end 'jw
'if not invTmpIinstrumentsSect2Taken then response.write "no invTmpIinstrumentsSect2Taken2"
'response.end
	end function
	
	function invTmpAssetsTaken()
		'test if asset inventory completed
		invTmpAssetsTaken = "0"
		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
		else
			emsg="instrAssetTaken: gc=" & session("groupCode")&"" & ", em=" & session("invEmail")&"" & ", lbl=" & session("lblVersion")&"" & ", usr=" & invUserName&"" & ", pw=" & invPassWord&""
			call restoreTmpInstrumentsDataError(emsg)
		end if

		if not isNull(p_id) and p_id <> "" then
			'check if user already took asset inventory and completed all asset sections
			Dim dbTmpInstConn, connTmpInstDB, rsTmpInst, sql
			dim firstPID, deletedPIDs, rsTmpInstd, delList(), dpid
			dbTmpInstConn = instConn
			set connTmpInstDB = server.CreateObject("ADODB.Connection")
			connTmpInstDB.Open dbTmpInstConn
			set rsTmpInst = server.CreateObject("ADODB.Recordset")

			sql = "select TOP 1 p_id, asset1, asset2, asset3, asset4, asset5, asset6 from instruments.userInvTmp where p_id='" & p_id & "'"
			rsTmpInst.Open sql,instConn,1,3
			if not rsTmpInst.BOF and not rsTmpInst.EOF then
				'onfile
				if isNull(rsTmpInst("asset1")) or rsTmpInst("asset1") = "" or isNull(rsTmpInst("asset2")) or rsTmpInst("asset2") = "" or isNull(rsTmpInst("asset3")) or rsTmpInst("asset3") = "" or isNull(rsTmpInst("asset4")) or rsTmpInst("asset4") = "" or isNull(rsTmpInst("asset5")) or rsTmpInst("asset5") = "" or isNull(rsTmpInst("asset6")) or rsTmpInst("asset6") = "" then
					'has not completed all of asset 1 - 6 sections
					invTmpAssetsTaken = "0"
					session("redirectedInventory")=1
					session("invPIDChk") = p_id 'restore original login pid on duplicate email
				else
					invTmpAssetsTaken = "1"
					session("redirectedInventory")=1
					session("invPIDChk") = p_id 'restore original login pid on duplicate email
				end if
			else
				'not onfile
				invTmpAssetsTaken = "0"
			end if

			rsTmpInst.Close
			Set rsTmpInst = Nothing
			connTmpInstDB.Close
			Set connTmpInstDB = Nothing
		end if
	end function
	
	function invTmpAssetsSect()
		'get current asset inventory section
		'response.write("<br><font color='orange'>section1: p_id=" & p_id & "</font>") 'jwdel
		invTmpAssetsSect = 0
		p_id=""
		if not isNull(session("groupCode")) and cstr(session("groupCode")) <> "" and not isNull(session("invEmail")) and session("invEmail") <> "" and not isNull(session("lblVersion")) and session("lblVersion") <> "" and not isNull(session("invUserName")) and session("invUserName") <> "" and not isNull(session("invPassWord")) and session("invPassWord") <> "" then
			p_id=session("invEmail") & "_" & session("groupCode") & "_" & session("lblVersion")
		else
			emsg="instrAssetSect-gc=" & session("groupCode") & "" & ", em=" & session("invEmail") & "" & ", lbl=" & session("lblVersion") & ""
			call restoreTmpInstrumentsDataError(emsg)
		end if
		if not isNull(p_id) and p_id <> "" then
			'check if user already took inventory and completed all asset sections
			Dim dbTmpInstConn, connTmpInstDB, rsTmpInst, sql
			dbTmpInstConn = instConn
			set connTmpInstDB = server.CreateObject("ADODB.Connection")
			connTmpInstDB.Open dbTmpInstConn
			set rsTmpInst = server.CreateObject("ADODB.Recordset")

			sql = "select TOP 1 p_id, asset1, asset2, asset3, asset4, asset5, asset6 from instruments.userInvTmp where p_id='" & p_id & "'"
			rsTmpInst.Open sql,instConn,1,3
			if not rsTmpInst.BOF and not rsTmpInst.EOF then
				'onfile
				if isNull(rsTmpInst("asset1")) or rsTmpInst("asset1") = "" or isNull(rsTmpInst("asset2")) or rsTmpInst("asset2") = "" or isNull(rsTmpInst("asset3")) or rsTmpInst("asset3") = "" or isNull(rsTmpInst("asset4")) or rsTmpInst("asset4") = "" or isNull(rsTmpInst("asset5")) or rsTmpInst("asset5") = "" or isNull(rsTmpInst("asset6")) or rsTmpInst("asset6") = "" then
					'has not completed all of asset 1 - 6 sections
					dim turlSect
					turlSect = 0
					for s=1 to 6
						if not isNull(rsTmpInst("asset" & s)) and rsTmpInst("asset" & s) <> "" then turlSect=s
					next
					invTmpAssetsSect = turlSect
				else
					'onfile - took inventory and completed asset sections 1 - 6
					invTmpAssetsSect = 6
				end if
			else
				'not onfile
				invTmpAssetsSect = 0
			end if

			rsTmpInst.Close
			Set rsTmpInst = Nothing
			connTmpInstDB.Close
			Set connTmpInstDB = Nothing
		end if
	end function

	function sendEmailTempInst(emailTo,emailFrom,emailSubject,emailMessage,emailBodyFormat)
		if session("onWeb") then
			if not isNull(parseEmailTempInst(emailTo)) then 
				if emailBodyFormat = 1 then
					HTML=0
				else
					HTML=1
				end if

			if(emailFrom = application("mainEmail")) Then
				fromName = application("companyName")
				else if(emailFrom = application("orderEmail")) Then
					fromName = "CLI Finance"
					else
					emailFrom = application("mainEmail")
					fromName = application("companyName")					
				end if
			end if

			Set rsDBfs = Server.CreateObject("ADODB.RecordSet")
			rsDBfs.CursorLocation = 3
			rsDBfs.Open "messages", emailConn, 1, 3 ' create a new account record
			rsDBfs.addNew
			rsDBfs("to") = emailTo
			rsDBfs("from") = emailFrom
			rsDBfs("fromName") = fromName
			rsDBfs("subject") = emailSubject
			rsDBfs("message") = emailMessage
			rsDBfs("format") = emailBodyFormat
			rsDBfs("sent") = 0
			rsDBfs.Update
			ID = rsDBfs("ID")
			rsDBfs.Close

			sendEmailTempInst = true

			end if
		end if
	end function
	
	function parseEmailTempInst(emailAddress) ' 6/6/2004
		validEmail = true
		if isNull(emailAddress) then emailAddress = ""
		emailAddress = trim(emailAddress) ' remove leading and trailing space characters
		for c = 1 to len(emailAddress)' search for valid email address characters
			charCode = mid(emailAddress,c,1)
			if not isNull(charCode) and charCode <> "" then
				charCode = asc(charCode)' keep only numbers and letters, -, @, _, and .
				if not validEmail then exit for' invalid - no need to continue loop
				if charCode < 48 then validEmail = false ' numbers chrs 48 - 57
				if charCode > 58 and charCode < 65 then validEmail = false ' letters chrs 65 - 90
				if charCode > 90 and charCode < 97 then validEmail = false ' lowercase letters chrs 97 - 122
				if charCode > 122 then validEmail = false
				if charCode = 45 then validEmail = true ' -
				if charCode = 46 then validEmail = true ' .
				if charCode = 64 then validEmail = true ' @
				if charCode = 95 then validEmail = true ' _
			end if
			
			if not validEmail then exit for
		next
		
		if inStr(emailAddress,"@") < 2 then validEmail = false' @ required
		if inStr(emailAddress,".") < 2 then validEmail = false' . required
		if inStr(emailAddress,".") = len(emailAddress) then validEmail = false' . cannot be at end
		
		if validEmail then parseEmailTempInst = emailAddress else parseEmailTempInst = null
	end function
	
'leave-commented-until-needed	createTmpInstrumentsTbls 'setup the temp table 'leave-commented-until-needed
'one-time-use-only-in-sql: Alter table userInvTmp add column UserIPAddress text(50) in instructions database
'one-time-use-only-in-sql: Alter table userInfo add column UserIPAddress text(50) in instructions database
'one-time-use-only-in-sql: Alter table userInfo add column invDateTimeCompleted DATETIME in instructions database
'one-time-use-only-in-sql: Alter table userInvTmpDet add column errorStatus text(100)
'one-time-use-only-in-sql: Alter table userInvTmpDet add column referrerURL text(100)
'one-time-use-only-in-sql: Alter table userInvTmpDet alter column errorStatus text(255)
'one-time-use-only-in-sql: Alter table userInvTmpDet alter column errorStatus text(255)
'one-time-use-only-in-sql: Alter table userInvTmpDet add column loginPID text(255)

%>
<script language="javascript" type="text/javascript" runat="server">
/*
 * A JavaScript implementation of the Secure Hash Algorithm, SHA-1, as defined
 * in FIPS PUB 180-1
 * Version 2.1a Copyright Paul Johnston 2000 - 2002.
 * Other contributors: Greg Holt, Andrew Kepert, Ydnar, Lostinet
 * Distributed under the BSD License
 * See http://pajhome.org.uk/crypt/md5 for details.
 */

/*
 * Configurable variables. You may need to tweak these to be compatible with
 * the server-side, but the defaults work in most cases.
 */
var v_invTmphexcase = 0;  /* hex output format. 0 - lowercase; 1 - uppercase        */
var v_invTmpb64pad  = "="; /* base-64 pad character. "=" for strict RFC compliance   */
var v_invTmpchrsz   = 8;  /* bits per input character. 8 - ASCII; 16 - Unicode      */

/*
 * These are the functions you'll usually want to call
 * They take string arguments and return either hex or base-64 encoded strings
 */
function f_invTmphex_sha1(s){return f_invTmpbinb2hex(f_invTmpcore_sha1(f_invTmpstr2binb(s),s.length * v_invTmpchrsz));}
function f_invTmpb64_sha1(s){return f_invTmpbinb2b64(f_invTmpcore_sha1(f_invTmpstr2binb(s),s.length * v_invTmpchrsz));}
function f_invTmpstr_sha1(s){return f_invTmpbinb2str(f_invTmpcore_sha1(f_invTmpstr2binb(s),s.length * v_invTmpchrsz));}
function f_invTmphex_hmac_sha1(key, data){ return f_invTmpbinb2hex(f_invTmpcore_hmac_sha1(key, data));}
function f_invTmpb64_hmac_sha1(key, data){ return f_invTmpbinb2b64(f_invTmpcore_hmac_sha1(key, data));}
function f_invTmpstr_hmac_sha1(key, data){ return f_invTmpbinb2str(f_invTmpcore_hmac_sha1(key, data));}

/*
 * Perform a simple self-test to see if the VM is working
 */
function f_invTmpsha1_vm_test()
{
  return f_invTmphex_sha1("abc") == "a9993e364706816aba3e25717850c26c9cd0d89d";
}

/*
 * Calculate the SHA-1 of an array of big-endian words, and a bit length
 */
function f_invTmpcore_sha1(x, len)
{
  /* append padding */
  x[len >> 5] |= 0x80 << (24 - len % 32);
  x[((len + 64 >> 9) << 4) + 15] = len;

  var w = Array(80);
  var a =  1732584193;
  var b = -271733879;
  var c = -1732584194;
  var d =  271733878;
  var e = -1009589776;

  for(var i = 0; i < x.length; i += 16)
  {
    var olda = a;
    var oldb = b;
    var oldc = c;
    var oldd = d;
    var olde = e;

    for(var j = 0; j < 80; j++)
    {
      if(j < 16) w[j] = x[i + j];
      else w[j] = f_invTmprol(w[j-3] ^ w[j-8] ^ w[j-14] ^ w[j-16], 1);
      var t = f_invTmpsafe_add(f_invTmpsafe_add(f_invTmprol(a, 5), f_invTmpsha1_ft(j, b, c, d)),
                       f_invTmpsafe_add(f_invTmpsafe_add(e, w[j]), f_invTmpsha1_kt(j)));
      e = d;
      d = c;
      c = f_invTmprol(b, 30);
      b = a;
      a = t;
    }

    a = f_invTmpsafe_add(a, olda);
    b = f_invTmpsafe_add(b, oldb);
    c = f_invTmpsafe_add(c, oldc);
    d = f_invTmpsafe_add(d, oldd);
    e = f_invTmpsafe_add(e, olde);
  }
  return Array(a, b, c, d, e);

}

/*
 * Perform the appropriate triplet combination function for the current
 * iteration
 */
function f_invTmpsha1_ft(t, b, c, d)
{
  if(t < 20) return (b & c) | ((~b) & d);
  if(t < 40) return b ^ c ^ d;
  if(t < 60) return (b & c) | (b & d) | (c & d);
  return b ^ c ^ d;
}

/*
 * Determine the appropriate additive constant for the current iteration
 */
function f_invTmpsha1_kt(t)
{
  return (t < 20) ?  1518500249 : (t < 40) ?  1859775393 :
         (t < 60) ? -1894007588 : -899497514;
}

/*
 * Calculate the HMAC-SHA1 of a key and some data
 */
function f_invTmpcore_hmac_sha1(key, data)
{
  var bkey = f_invTmpstr2binb(key);
  if(bkey.length > 16) bkey = f_invTmpcore_sha1(bkey, key.length * v_invTmpchrsz);

  var ipad = Array(16), opad = Array(16);
  for(var i = 0; i < 16; i++)
  {
    ipad[i] = bkey[i] ^ 0x36363636;
    opad[i] = bkey[i] ^ 0x5C5C5C5C;
  }

  var hash = f_invTmpcore_sha1(ipad.concat(f_invTmpstr2binb(data)), 512 + data.length * v_invTmpchrsz);
  return f_invTmpcore_sha1(opad.concat(hash), 512 + 160);
}

/*
 * Add integers, wrapping at 2^32. This uses 16-bit operations internally
 * to work around bugs in some JS interpreters.
 */
function f_invTmpsafe_add(x, y)
{
  var lsw = (x & 0xFFFF) + (y & 0xFFFF);
  var msw = (x >> 16) + (y >> 16) + (lsw >> 16);
  return (msw << 16) | (lsw & 0xFFFF);
}

/*
 * Bitwise rotate a 32-bit number to the left.
 */
function f_invTmprol(num, cnt)
{
  return (num << cnt) | (num >>> (32 - cnt));
}

/*
 * Convert an 8-bit or 16-bit string to an array of big-endian words
 * In 8-bit function, characters >255 have their hi-byte silently ignored.
 */
function f_invTmpstr2binb(str)
{
  var bin = Array();
  var mask = (1 << v_invTmpchrsz) - 1;
  for(var i = 0; i < str.length * v_invTmpchrsz; i += v_invTmpchrsz)
    bin[i>>5] |= (str.charCodeAt(i / v_invTmpchrsz) & mask) << (32 - v_invTmpchrsz - i%32);
  return bin;
}

/*
 * Convert an array of big-endian words to a string
 */
function f_invTmpbinb2str(bin)
{
  var str = "";
  var mask = (1 << v_invTmpchrsz) - 1;
  for(var i = 0; i < bin.length * 32; i += v_invTmpchrsz)
    str += String.fromCharCode((bin[i>>5] >>> (32 - v_invTmpchrsz - i%32)) & mask);
  return str;
}

/*
 * Convert an array of big-endian words to a hex string.
 */
function f_invTmpbinb2hex(binarray)
{
  var hex_tab = v_invTmphexcase ? "0123456789ABCDEF" : "0123456789abcdef";
  var str = "";
  for(var i = 0; i < binarray.length * 4; i++)
  {
    str += hex_tab.charAt((binarray[i>>2] >> ((3 - i%4)*8+4)) & 0xF) +
           hex_tab.charAt((binarray[i>>2] >> ((3 - i%4)*8  )) & 0xF);
  }
  return str;
}

/*
 * Convert an array of big-endian words to a base-64 string
 */
function f_invTmpbinb2b64(binarray)
{
  var tab = "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
  var str = "";
  for(var i = 0; i < binarray.length * 4; i += 3)
  {
    var triplet = (((binarray[i   >> 2] >> 8 * (3 -  i   %4)) & 0xFF) << 16)
                | (((binarray[i+1 >> 2] >> 8 * (3 - (i+1)%4)) & 0xFF) << 8 )
                |  ((binarray[i+2 >> 2] >> 8 * (3 - (i+2)%4)) & 0xFF);
    for(var j = 0; j < 4; j++)
    {
      if(i * 8 + j * 6 > binarray.length * 32) str += v_invTmpb64pad;
      else str += tab.charAt((triplet >> 6*(3-j)) & 0x3F);
    }
  }
  return str;
}
</script>