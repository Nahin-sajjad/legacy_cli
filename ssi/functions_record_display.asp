<%
'	ver 5.0 2/26/2004
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com

'	<!--#include virtual='/ssi/functions_record_display.asp'-->

'	Functions & subs
'	currencyTest()
'	sortColumn()
'	openGlossaryWindow()
'	updateTable()
'	jScript delete_selected
'	lineFeed()
'	hr()
'	displayMsg()
'	displayValidationMsg()
'	showRecordCount()
'	showPages()
'	setDate()
'	addSpace()
'	getLastPayment()
'	addZero()

'	getGroupLeaderName()
'	getGroupLeaderFirstName()
'	getGroupLeaderEmail()
'	getGroupLeaderPhone()

'	SwapRows()
'   Sort3Way()

	function currencyTest(theAmount)
		if isNumeric(theAmount) then
			currencyTest = formatCurrency(theAmount,2,-1,0,-1)
			else
				currencyTest = "N/A"
		end if
	end function
	
%>
<script language='JavaScript'>
<!--
	
	function sortColumn( sortByField ) { // 1/20/2005
		if (document.searchForm.sortBy.value == sortByField ) {// sort by same column 
			if (document.searchForm.lowHigh.value == 'true' ) {
				document.searchForm.lowHigh.value = 'false';
				} else { document.searchForm.lowHigh.value = 'true'	}
			} else {// reset column sort to Ascending
				document.searchForm.lowHigh.value = 'true';
			}
		
		document.searchForm.sortBy.value = sortByField;
		document.searchForm.submit();
		}

//-->
</script>

<!-- From ssi/display_funtions-->

<script language='JavaScript'>
<!--

//	help popup window
	var GlossaryWindow
	function openGlossaryWindow(term) {
		if (!GlossaryWindow || GlossaryWindow.closed) {
			GlossaryWindow=window.open( 'kb/glossary.asp?term=' + term ,'glossary','scrollbars,resizable,height=500,width=640' );
			if (!GlossaryWindow.opener) {
				GlossaryWindow.opener = window;
				}
			} else {
				GlossaryWindow.location.href = 'kb/glossary.asp?term=' + term; // pass in ID to the same window
				GlossaryWindow.focus();
			}
		}

//	popup_table editor window
	var updateTableWindow
	function updateTable(tableName,windowWidth,windowHeight) {

		var pageName = 'popup_table_display.asp?tableName=' + tableName;
		
		if (!updateTableWindow || updateTableWindow.closed) {
			updateTableWindow=window.open( pageName ,'popup_table','scrollbars,height=' + windowHeight + ',width=' + windowWidth );
			if (!updateTableWindow.opener) {
				updateTableWindow.opener = window;
				}
			} else {
				updateTableWindow.location.href = pageName; // pass in ID to the same window
				updateTableWindow.focus();
			}
		}

//-->
</script>

<!-- delete_selected 1.3 11/2/2001 -->
<script language='JavaScript'>
<!--
	
	var delete_normal = new Image(); delete_normal.src = '../images/system/icon_delete.gif';
	var delete_hov = new Image(); delete_hov.src = '../images/system/icon_delete_hover.gif';
	var delete_select = new Image(); delete_select.src = '../images/system/icon_delete_select.gif';
	var delSelected = new Image(100,22); delSelected.src = '../images/system/text_delete_selected.gif';
	var delSelected_hov = new Image(100,22); delSelected_hov.src = '../images/system/text_delete_selected_hover.gif';
	var spacer = new Image(); spacer.src = '../images/spacer.gif'
	var deleteCount = 0

	function addDel(delNum) {// if delete field is not already checked, check it
		if (document.deleteForm ["box" + delNum].value == "false") {
			document ["del" + delNum].src = delete_select.src;
			document.deleteForm ["box" + delNum].value = delNum;
			deleteCount += 1
			document.delSelected.src = '../images/system/text_delete_selected.gif'
			} else {// uncheck the delete field
				document ["del" + delNum].src = delete_normal.src;
				document.deleteForm ["box" + delNum].value = "false";
				deleteCount -= 1
				}// else
		
			if (deleteCount == 0 ) {
				document.delSelected.src = spacer.src
				}
		}// addDel
	
	function delHov(delNum) {
		if (document.deleteForm ["box" + delNum].value == "false") {
			document ["del" + delNum].src = delete_hov.src;
			}
		}// delHov
		
	function delOut(delNum) {
		if (document.deleteForm ["box" + delNum].value == "false") {
			document ["del" + delNum].src = delete_normal.src;
			}
		}// delOut
		
	function deleteSelected() {
		if (deleteCount != 0 ) {
			if (confirm("This will remove all selected rows and this action is permanent. Do you want to proceed?")) {
				document.deleteForm.submit();
				}
			}
		}// deleteSelected()
		
	function sendHov() {
		if (deleteCount != 0 ) {
			document.delSelected.src = delSelected_hov.src
			
			}
		}// sendHov
		
	function sendOut() {
		if (deleteCount != 0 ) {
			document.delSelected.src = delSelected.src
			}
		}// sendOut
		
//-->
</script><!-- end delete_selected -->

<%
	
	sub lineFeed(lineHeight) '	Add a line space: 5/12/5
		Response.Write("<tr>" & chr(10))
		Response.Write("	<td colspan='" & colSpan & "'><img src='../images/spacer.gif' height='" & lineHeight & "' width='2'></td>" & chr(10))
		Response.Write("</tr>" & chr(10))
	end sub
	
	sub hr() '	Draw a horizontal rule: 6/6/2002
		Response.Write("<tr>" & chr(10))
		Response.Write("	<td class='tableFont' colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td>" & chr(10))
		Response.Write("</tr>" & chr(10))
	end sub
	
	function hrLine()
		hrLine = "<tr>" & chr(10)
		hrLine = hrLine & "	<td class='tableFont' colspan='" & colSpan & "'><img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'></td>" & chr(10)
		hrLine = hrLine & "</tr>" & chr(10)
	end function

	function displayMsg(msgText) ' 9/19/2005
		if msgText <> "" then
			iconHtml = "<img src='../images/system/icon_check.gif'>"
			if inStr(lcase(msgText),"error") or inStr(lcase(msgText),"no actions") or inStr(lcase(msgText),"please enter") or inStr(lcase(msgText),"no account") or inStr(lcase(msgText),"please tell") or inStr(lcase(msgText),"not be found") then iconHtml = "<img src='../images/system/icon_ex.gif' align='middle'>"
			
			Response.Write("<tr>" & chr(10))
			Response.Write("	<td class='formField' colspan='" & colSpan & "' align='center'>" & iconHtml & "&nbsp;" & msgText & "</td>" & chr(10))
			Response.Write("</tr>" & chr(10))
		end if
	end function

	sub displayValidationMsg(msgCode,singleMessage)'	1/13/2005
		if msgCode <> "" and isNumeric(msgCode) then
			Response.Write("  <tr>" & chr(10))
			Response.Write("	<td class='formField' colspan='" & colSpan & "' align='center' valign='top'><img src='../images/system/icon_ex.gif' width='20' height='20'>&nbsp;<font color='#990000'><b>More information is required</b></font>")
			
			if singleMessage then
				Response.write("<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<b>" & msgText(msgCode) & "</b>")
				else
					for c = len(msgCode) to 1 step -1
						Response.write("<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<b>" & msgText(cInt(mid(msgCode,c,1))) & "</b>")
					next
			end if
			Response.Write("<br>&nbsp;</td></tr>" & chr(10))
		end if
	end sub
	
'	7/28/2006
'	Display text like "There are 47 customer accounts on file":
'	call showRecordCount( 12 , "order" , "orders" , " unshipped <!-!>" & yearFilterText & " on file." , t/f , "orders" )
	function showRecordCount(rCount,pageSingle,pageMultiple,rCountText,allOrders,frameName)
		if left(rCountText,5) = "Error" then
			rCountText = "<font color='#990000'>" & rCountText & "</font>"' error color
			else
				hrCode = ""'<img src='../images/spacer_h1.gif' width='" & tableWidth & "' height='2'><br>"
				select case rCount
					case 0
						rCountText = "There are no " & replace(rCountText,"<!-!>",lCase(pageMultiple))
					case 1
						rCountText = hrCode & "There is one " & replace(rCountText,"<!-!>",lCase(pageSingle))
					case else
						rCountText = hrCode & "There are " & rCount & " " & replace(rCountText,"<!-!>",lCase(pageMultiple))
				end select
				rCountText = "<font color='#663300'>" & rCountText & "</font>"' record count display color
		end if
		
		Response.Write("<tr>" & chr(10))
		Response.Write("<td class='tableHeading' colspan='" & colSpan & "'>" & rCountText )
		if not allOrders then Response.Write("<br><img src='../images/nav_dot.gif' width='10' height='18'>&nbsp;<a href='" & frameName & ".asp' class='tableHeadingLink'>Show all " & pageMultiple & "</a>")
		Response.Write("</td>")
		Response.Write("</tr>" & chr(10))
	end function

'	++++++	Items per page system
	function showPages(rCount,itemsPerPage,pageNum,frameName)'	Display text like "Pages: 1 2 3 | Next page | Records 1 to 100 listed." ' 8/30/2004
		pageCount = int(rCount / itemsPerPage)
		if pageCount < (rCount / itemsPerPage) then pageCount = pageCount + 1
		for c = 1 to pageCount
			if c = pageNum then
				showPages = showPages & "<font color='#990000'><b>" & c & "</b></font>&nbsp;"
				else
					showPages = showPages & "<a href='" & frameName & ".asp?search=hold&filterField=" & filterField & "&sortBy=" & sortBy & "&lowHigh=" & lowHigh & "&pageNum=" & c & "' class='tableHeadingLink'>" & c & "</a> "
			end if
		next
		
		if pageNum > 1 then ' show previous page link
			showPages = showPages & "|&nbsp;<a href='" & frameName & ".asp?search=hold&filterField=" & filterField & "&sortBy=" & sortBy & "&lowHigh=" & lowHigh & "&pageNum=" & pageNum-1 & "' class='tableHeadingLink'>Previous page</a>&nbsp;"
		end if
		
		if rCount > (pageNum * itemsPerPage) then ' show next page link
			showPages = showPages & "|&nbsp;<a href='" & frameName & ".asp?search=hold&filterField=" & filterField & "&sortBy=" & sortBy & "&lowHigh=" & lowHigh & "&pageNum=" & pageNum+1 & "' class='tableHeadingLink'>Next page</a>"
		end if
			
		if rCount > itemsPerPage then
			endCount = rCount
			if ((pageNum) * itemsPerPage) < rCount then endCount = ((pageNum-1) * itemsPerPage) + itemsPerPage
			showCount = " | Records " & ((pageNum-1) * itemsPerPage)+1 & " to " & endCount & " listed."
		end if

		Response.Write("<tr>" & chr(10))
		Response.Write("	<td class='tableHeading' colspan='" & colSpan & "'>Pages:&nbsp;" & showPages & showCount & "</td>" & chr(10))
		Response.Write("</tr>" & chr(10))
	end function

	function setDate(theDate)' 10/10/2001
		if isDate(theDate) then ' turn 7/26/2001 into 7/26/01
			setDate = month(theDate) & "/" & day(theDate) & "/" & right(theDate,2)
		else
			setDate = "&nbsp;"
		end if		
	end function

	function setDate0(theDate)' 10/10/2001
		if isDate(theDate) then ' turn 7/26/2001 into 7/26/01
			setDate0 = right("0" & month(theDate),2) & "/" & right("0" & day(theDate),2) & "/" & right("0" & right(theDate,2),2)
		else
			setDate0 = "&nbsp;"
		end if		
	end function

	function addSpace(theField)
		if isNull(theField) then theField = "&nbsp;"
		addSpace = theField
	end function
	
	function getLastPayment(subID) ' member ID  5/11/5
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		rsDBfunction.Open "SELECT orderDetails.datePaid FROM orderDetails WHERE ID=" & subID & " ORDER BY datePaid DESC", recordsConn, 1,1
		if rsDBfunction.bof and rsDBfunction.EOF then
			getLastPayment = null
			else
				getLastPayment = rsDBfunction("datePaid")
		end if
		rsDBfunction.Close
		set rsDBfunction = nothing
	'		Response.Write("subID=" & subID )
	'		Response.Write("getLastPayment=" & getLastPayment )
	end function
	
	

	function addZero(value) ' turns 52.8 into 52.80
		if value = "" or isNull(value) then value = 0
		if isNumeric(value) then addZero = formatNumber(value,2,-1,0)
	end function
	
	
	function getGroupLeaderName(subType,subID) ' 1/23/7
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		if subType = "gc" then ' get ID from group code first
			subSQL = "SELECT info.ID FROM info WHERE groupCode=" & subID
			subID = 0 ' default
			rsDBfunction.open subSql, logConn, 1,1
			if not rsDBfunction.BOF and not rsDBfunction.EOF then subID = rsDBfunction("ID")
			rsDBfunction.close
		end if
		
		subSQL = "SELECT account.firstName, account.lastName FROM records.account WHERE ID=" & subID
		getGroupLeaderName = ""
		if subID <> "" and isNumeric(subID) then
			rsDBfunction.Open subSQL, recordsConn, 0,1
			if not rsDBfunction.BOF and not rsDBfunction.EOF then
				getGroupLeaderName = rsDBfunction("lastName")
				if not isNull(rsDBfunction("firstName")) and rsDBfunction("firstName") <> "" then getGroupLeaderName = rsDBfunction("firstName") & " " & getGroupLeaderName
			end if
			if isNull(getGroupLeaderName) or getGroupLeaderName = "" then getGroupLeaderName = "No name on file"
			rsDBfunction.Close
		end if
		if getGroupLeaderName = "" then getGroupLeaderName = "No name record found"
		set rsDBfunction = nothing
	end function

		function getGroupLeaderFirstName(subType,subID) ' 1/23/7
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		if subType = "gc" then ' get ID from group code first
			subSQL = "SELECT info.ID FROM info WHERE groupCode=" & subID
			subID = 0 ' default
			rsDBfunction.open subSql, logConn, 1,1
			if not rsDBfunction.BOF and not rsDBfunction.EOF then subID = rsDBfunction("ID")
			rsDBfunction.close
		end if
		
		subSQL = "SELECT account.firstName FROM records.account WHERE ID=" & subID
		getGroupLeaderFirstName = ""
		if subID <> "" and isNumeric(subID) then
			rsDBfunction.Open subSQL, recordsConn, 0,1
			if not rsDBfunction.BOF and not rsDBfunction.EOF then
				getGroupLeaderFirstName = rsDBfunction("firstName")
			end if
			if isNull(getGroupLeaderFirstName) or getGroupLeaderFirstName = "" then getGroupLeaderFirstName = "No name on file"
			rsDBfunction.Close
		end if
		if getGroupLeaderFirstName = "" then getGroupLeaderFirstName = "No first name record found"
		set rsDBfunction = nothing
	end function
	
	function getGroupLeaderEmail(subID) ' 1/23/7
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		subSQL = "SELECT account.email FROM records.account WHERE ID=" & subID
		getGroupLeaderEmail = ""
		if subID <> "" and isNumeric(subID) then
			rsDBfunction.Open subSQL, recordsConn, 0,1
			if not rsDBfunction.BOF and not rsDBfunction.EOF then getGroupLeaderEmail = rsDBfunction("email")
			rsDBfunction.Close
			if isNull(getGroupLeaderEmail) then getGroupLeaderEmail = ""
		end if
		set rsDBfunction = nothing
	end function
	
	function getGroupLeaderPhone(subID) ' 1/23/7
		set rsDBfunction = Server.CreateObject("ADODB.Recordset")
		subSQL = "SELECT accountInfo.phoneNum FROM records.accountInfo WHERE ID=" & subID
		getGroupLeaderPhone = ""
		if subID <> "" and isNumeric(subID) then
			rsDBfunction.Open subSQL, recordsConn, 0,1
			if not rsDBfunction.BOF and not rsDBfunction.EOF then getGroupLeaderPhone = rsDBfunction("phoneNum")
			rsDBfunction.Close
			if isNull(getGroupLeaderPhone) then getGroupLeaderPhone = ""
		end if
		set rsDBfunction = nothing
	end function
		
	Function Sort3Way( arrArray, sortv1, sortv2, sortv3, sortd, alen )
		'sorts a multi-dimensional array 3 ways (sort field 1, sort field 2, sort field 3, full text line)
		'arrArray = 3-way multi-dimensional array to sort
		'sortv1 = 1st sort attribute to sort by
		'sortv2 = 2nd sort attribute to sort by
		'sortv3 = 3rd sort attribute to sort by
		'sortd = descending sort (True/False)
		'alen = length of arrArray array (length of array can be much larger than alen, but alen marks where sorting lookup stops)
		Dim row, j, val1, val2, skip
		Dim StartingV( 0,3 ), NewKeyV( 0,3 ), swap_pos
		dim val1a, val1b, val2a, val2b
		For row = 0 To alen - 1
			StartingV( 0,0 ) = arrArray( row,0 )
			StartingV( 0,1 ) = arrArray( row,1 )
			StartingV( 0,2 ) = arrArray( row,2 )
			StartingV( 0,3 ) = arrArray( row,3 )
			NewKeyV( 0,0 ) = arrArray( row,0 )
			NewKeyV( 0,1 ) = arrArray( row,1 )
			NewKeyV( 0,2 ) = arrArray( row,2 )
			NewKeyV( 0,3 ) = arrArray( row,3 )
			swap_pos = row
			For j = row + 1 to alen
				if not(sortd) then
					val1=arrArray( j,sortv1 )
					val2=NewKeyV( 0,sortv1 )
				else
					val2=arrArray( j,sortv1 )
					val1=NewKeyV( 0,sortv1 )
				end if
				if IsNumeric(val1) and val1 <> "" and IsNumeric(val2) and val2 <> "" then
					'do nothing
				else
					val1 = lcase(val1)
					val2 = lcase(val2)
				end if
				If val1 < val2 Then
					swap_pos = j
					NewKeyV( 0,0 ) = arrArray( j,0 )
					NewKeyV( 0,1 ) = arrArray( j,1 )
					NewKeyV( 0,2 ) = arrArray( j,2 )
					NewKeyV( 0,3 ) = arrArray( j,3 )
				End If
			Next
			If swap_pos <> row Then 'swap rows for sort
				arrArray( swap_pos,0 ) = StartingV( 0,0 )
				arrArray( swap_pos,1 ) = StartingV( 0,1 )
				arrArray( swap_pos,2 ) = StartingV( 0,2 )
				arrArray( swap_pos,3 ) = StartingV( 0,3 )
				arrArray( row,0 ) = NewKeyV( 0,0 )
				arrArray( row,1 ) = NewKeyV( 0,1 )
				arrArray( row,2 ) = NewKeyV( 0,2 )
				arrArray( row,3 ) = NewKeyV( 0,3 )
			End If	
		Next
		For row = 0 To alen - 1: do 'do 2nd sort on 2nd sort attribute when matching 1st sort attribute
			val1a = arrArray( row,sortv1 ): val1b = arrArray( row+1,sortv1 )
			if IsNumeric(val1a) and val1a <> "" and IsNumeric(val1b) and val1b <> "" then
				'do nothing
			else
				val1a = lcase(val1a)
				val1b = lcase(val1b)
			end if
			if val1a = val1b then
				val2a = arrArray( row,sortv2 ): val2b = arrArray( row+1,sortv2 )
				if IsNumeric(val2a) and val2a <> "" and IsNumeric(val2b) and val2b <> "" then
					'do nothing
				else
					val2a = lcase(val2a)
					val2b = lcase(val2b)
				end if
				if not(sortd) then
					if val2a <= val2b then exit do 'properly sorted, do nothing
				else
					if val2a >= val2b then exit do 'properly sorted, do nothing
				end if
			else
			  exit do 'properly sorted, do nothing
			end if
			RowSwap3Way arrArray, row 'swap row with row+1 for proper sort
			row=-1
			exit do
		loop while false: Next 'do-loop used to do a continue command
		For row = 0 To alen - 1: do 'do 3rd sort on 3rd sort attribute when matching 1st and 2nd sort attributes
			val1a = arrArray( row,sortv1 ): val1b = arrArray( row+1,sortv1 )
			if IsNumeric(val1a) and val1a <> "" and IsNumeric(val1b) and val1b <> "" then
				'do nothing
			else
				val1a = lcase(val1a)
				val1b = lcase(val1b)
			end if
			val2a = arrArray( row,sortv2 ): val2b = arrArray( row+1,sortv2 )
			if IsNumeric(val2a) and val2a <> "" and IsNumeric(val2b) and val2b <> "" then
				'do nothing
			else
				val2a = lcase(val2a)
				val2b = lcase(val2b)
			end if
			val3a = arrArray( row,sortv3 ): val3b = arrArray( row+1,sortv3 )
			if IsNumeric(val3a) and val3a <> "" and IsNumeric(val3b) and val3b <> "" then
				'do nothing
			else
				val3a = lcase(val3a)
				val3b = lcase(val3b)
			end if
			if val1a = val1b and val2a = val2b then
				if not(sortd) then
					if val3a <= val3b then exit do 'properly sorted, do nothing
				else
					if val3a >= val3b then exit do 'properly sorted, do nothing
				end if
			else
			  exit do 'properly sorted, do nothing
			end if
			RowSwap3Way arrArray, row 'swap row with row+1 for proper sort
			row=-1
			exit do
		loop while false: Next 'do-loop used to do a continue command
		Sort3Way=arrArray 'return array 
	End Function

	Sub RowSwap3Way( arr, row )
		'3-way row swap with row+1 of array arr (sort field 1, sort field 2, sort field 3, full text line)
		'arr = 3 multi-dimensional array
		'row = integer of row being swapped with row+1
		dim StartV( 0,3 )
		StartV( 0,0 ) = arr ( row,0 )
		StartV( 0,1 ) = arr ( row,1 )
		StartV( 0,2 ) = arr ( row,2 )
		StartV( 0,3 ) = arr ( row,3 )
		arr ( row,0 ) = arr( row+1,0 )
		arr ( row,1 ) = arr( row+1,1 )
		arr ( row,2 ) = arr( row+1,2 )
		arr ( row,3 ) = arr( row+1,3 )
		arr ( row+1,0 ) = StartV( 0,0 )
		arr ( row+1,1 ) = StartV( 0,1 )
		arr ( row+1,2 ) = StartV( 0,2 )
		arr ( row+1,3 ) = StartV( 0,3 )
	End Sub
	
%>