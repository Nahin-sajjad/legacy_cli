<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from www.reliefintheworld.com

	Response.Buffer = true
'	if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
	if not session("passAccess") then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->
	
<!--#include virtual='/ssi/asi_record_display.asp'-->

<!--#include virtual='/ssi/functions_record_display.asp'-->

<!--#include virtual='/ssi/functions_formatting.asp'-->

	
<%
'	+++++	Define page vars
	pageSingle = "System Emails"
	pageMultiple = "System Emails"
	frameName = "email"

	pageTitle = "System Emails"
	basePageTitle = "System Emails"
	
	set rsDB = Server.CreateObject("ADODB.RecordSet")



	daysToDisplay = 30
	cutoffDate = DateAdd("d", -daysToDisplay, Date) ' get date of x days ago
	cutoffDate = FormatDateTime(cutoffDate,0)
	'response.write("<br><br>cutoffDate:" & cutoffDate)

	cutoffDateFormatted = formatDateV2("%Y-%m-%j %g:%i:%s", UDate(cutoffDate))
	'response.write("<br><br>cutoffDateFormatted: " & cutoffDateFormatted)

	rsDB.Open "SELECT * FROM emails.messages WHERE addedToQueue >= '"& cutoffDateFormatted & "'" , emailConn , 0, 3
'	rsDB.Open "SELECT * FROM messages", emailConn , 0, 3
	if rsDB.EOF then
		response.Write("<tr><td>no emails found</td></tr>")
	Else
		Do while not rsDB.EOF	
			emailID = rsDB("ID")
			emailTo = rsDB("to")
			emailFrom = rsDB("from")
'			emailFromName = rsDB("fromName")
			emailsubject = rsDB("subject")
			emailMessage = rsDB("message")
			emailaddedToQueue = CDate(rsDB("addedToQueue"))
			emailSent = rsDB("sent")
'			emailSent = CDate( rsDB("sent") )
'			emailNotes = rsDB("notes")
			emailAttachment = rsDB("attachment")

								
			if emailAttachment <> "" then
				messageHTML = "<button type='button' class='btn btn-default btn-xs btn-block' id='btnViewEmail" & emailID & "' data-toggle='modal' data-target='#myModal" & emailID & "'>"
				messageHTML = messageHTML & "<span class='glyphicon glyphicon-paperclip' aria-hidden='true'></span> View"
				messageHTML = messageHTML & "</button>"
			else 
				messageHTML = "<button type='button' class='btn btn-default btn-xs btn-block' id='btnViewEmail" & emailID & "' data-toggle='modal' data-target='#myModal" & emailID & "'>"
				messageHTML = messageHTML & "<span class='glyphicon glyphicon-envelope' aria-hidden='true'></span> View"
				messageHTML = messageHTML & "</button>"
			end if
			
			messageHTML = messageHTML & "<input type='hidden' id='IdBtnViewEmail_btnViewEmail" & emailID & "' value='" & emailID & "'>"
			
			messageHtmlStripped = stripHTML(emailMessage)

			
			tableBody = tableBody & "<tr>"
'			tableBody = tableBody & "<td>" & emailID & "</td>"
			tableBody = tableBody & "<td>" & emailTo & "</td>"
			tableBody = tableBody & "<td>" & emailFrom & "</td>"
'			tableBody = tableBody & "<td>" & emailFromName & "</td>"
			tableBody = tableBody & "<td>" & emailsubject & "</td>"
			tableBody = tableBody & "<td>" & messageHTML & "<div style='display:none;'></div>"
'			tableBody = tableBody & "<td>" & messageHTML & "<div style='display:none;'>" & messageHtmlStripped & "</div>"
			tableBody = tableBody & "</td>"

			tableBody = tableBody & "<td style='white-space: nowrap;'>" & emailaddedToQueue & "</td>"
			
			select case emailSent
				case "error"
					tableBody = tableBody & "<td width='170' style='white-space: nowrap;'>" & emailSent & "</td>"
				case "0"
					tableBody = tableBody & "<td width='170'>sending...</td>"
				case else
				if IsDate(emailSent) then
					emailSent = CDate(emailSent)
				end if
				tableBody = tableBody & "<td width='170'>" & emailSent & "</td>"
			end select

			if emailSent = "error" then
			else
			end if



'			tableBody = tableBody & "<td>" & emailNotes & "</td>"
'			tableBody = tableBody & "<td>" & attachmentFlag & "</td>"
			tableBody = tableBody & "</tr>"

			rsDB.MoveNext

		Loop		
	end if
	rsDB.Close
						
	set rsDB = Nothing
	
%>
<html>
<head>
    <!-- jQuery (necessary for Bootstrap's JavaScript plugins) -->
    <script src="https://ajax.googleapis.com/ajax/libs/jquery/1.11.3/jquery.min.js"></script>

    <!-- Bootstrap -->
    <link href="/Scripts/bootstrap/css/bootstrap.min.css" rel="stylesheet">
    <!-- Bootstrap theme -->
    <script src="/Scripts/bootstrap/js/bootstrap.min.js"></script>

    <script src="/Scripts/DataTables/media/js/jquery.dataTables.min.js"></script>
    <script src="/Scripts/DataTables/media/css/dataTables.bootstrap.min.css"></script>

    <link href="/Scripts/DataTables/media/css/jquery.dataTables.min.css" rel="stylesheet">

    <script src="//cdnjs.cloudflare.com/ajax/libs/moment.js/2.8.4/moment.min.js"></script>
    <script src="//cdn.datatables.net/plug-ins/1.10.15/sorting/datetime-moment.js"></script>


<script>
$(document).ready(function() {
    $('#emailTable').DataTable( {
        "order": [[ 4, "desc" ]]
    } );
} );

</script>

<style>
 td{
	 font-size:0.9em;
	 
 }

</style>


</head>

<body onLoad="<%=onLoadMenu%>" leftmargin='0' rightmargin='0' topmargin='0' bottommargin='0' marginheight='0' marginwidth='0'>

<!--#include virtual='/ssi/banner_admin.asp'-->

<div class="container-fluid">
<div class="row">
<div class="col-lg-12">
<h4>Emails sent from the system from the last <%=daysToDisplay%> days</h4>
<div>
<p><span class="glyphicon glyphicon-info-sign" aria-hidden="true"></span>
<a href="#" data-toggle="popover" data-trigger="focus" title="" data-content="When a system email is generated, it is first added to a queue.  Emails are are fired from the queue once every minute.  Once the email has been sent from the queue, it will appear in this table.">These results may be delayed by up to a minute</a>
</p></div>
<table id="emailTable" class="table table-striped table-bordered order-column table-condensed" width="100%">
    <thead>
        <tr>
<!--            <th>ID</th>-->
            <th>To</th>
            <th>From</th>
<!--            <th>From Name</th>-->
            <th>Subject</th>
            <th>Message</th>
	        <th>addedToQueue</th>
            <th>Sent</th>
<!--            <th>Notes</th>-->
<!--            <th>Attachment</th>-->
        </tr>
    </thead>
    
    <tbody>
    <%=tableBody%>
    </tbody>
    
    <tfoot>
        <tr>
<!--            <th>ID</th>-->
            <th>To</th>
            <th>From</th>
<!--            <th>From Name</th>-->
            <th>Subject</th>
            <th>Message</th>
            <th>addedToQueue</th>
            <th>Sent</th>
<!--            <th>Notes</th>-->
<!--            <th>Attachment</th>-->
        </tr>
    </tfoot>
</table>
</div>
</div>
</div>
<!--#include virtual='/ssi/footer_admin.asp'-->

<script>
$( ".btn" ).click(function(event) {
	$('.btn').blur();
//	alert(event.target.id);
	var btnViewID = event.target.id;
	var emailID = $( "#IdBtnViewEmail_" + btnViewID).val();
	PopupCenter('email_Container.asp?emailID=' + emailID, 'title', '1050', '650');
});

// popover demo
$(document).ready(function(){
    $('[data-toggle="popover"]').popover();
});

function PopupCenter(url, title, w, h) {  
    // Fixes dual-screen position                         Most browsers      Firefox  
    var dualScreenLeft = window.screenLeft != undefined ? window.screenLeft : screen.left;  
    var dualScreenTop = window.screenTop != undefined ? window.screenTop : screen.top;  
              
    width = window.innerWidth ? window.innerWidth : document.documentElement.clientWidth ? document.documentElement.clientWidth : screen.width;  
    height = window.innerHeight ? window.innerHeight : document.documentElement.clientHeight ? document.documentElement.clientHeight : screen.height;  
              
    var left = ((width / 2) - (w / 2)) + dualScreenLeft;  
    var top = ((height / 2) - (h / 2)) + dualScreenTop;  
    var newWindow = window.open(url, title, 'scrollbars=yes, width=' + w + ', height=' + h + ', top=' + top + ', left=' + left);  
  
    // Puts focus on the newWindow  
    if (window.focus) {  
        newWindow.focus();  
    }  
}  
</script>

</body>
</html>