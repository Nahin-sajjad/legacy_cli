<%
'   Ver 3.0 9/20/2006
'   All code property of Relief in the World
'   Not to be reused without written permission from www.reliefintheworld.com

Response.Buffer = True
' if not session("adminAccess") then Response.Redirect("login.asp?task=logout")
If Not Session("passAccess") Then Response.Redirect("login.asp?task=logout")
%>

<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/asi_record_display.asp'-->
<!--#include virtual='/ssi/functions_record_display.asp'-->
<!--#include virtual='/ssi/functions_formatting.asp'-->

<%
' ---------- helpers (no IIf in VBScript) ----------
Function HtmlOrNbsp(v)
  If IsNull(v) Then
    HtmlOrNbsp = "&nbsp;"
  Else
    Dim s: s = CStr(v)
    If s = "" Then s = "&nbsp;"
    HtmlOrNbsp = s
  End If
End Function

Function SafeDateStr(v)
  If IsNull(v) Or v = "" Then
    SafeDateStr = ""
  Else
    On Error Resume Next
    SafeDateStr = CDate(v)
    If Err.Number <> 0 Then SafeDateStr = CStr(v)
    On Error GoTo 0
  End If
End Function
' -----------------------------------------------

' +++++ Define page vars
Dim pageSingle, pageMultiple, frameName
Dim pageTitle, basePageTitle
Dim rsDB
Dim emailIdQuery
Dim emailID, emailTo, emailFrom, emailFromName, emailSubject, emailMessage
Dim emailaddedToQueue, emailSent, emailAttachment
Dim emailAttachmentArray, emailAttachmentFilename, attachFlag

pageSingle   = "System Emails"
pageMultiple = "System Emails"
frameName    = "email"

pageTitle    = "System Emails"
basePageTitle= "System Emails"

Set rsDB = Server.CreateObject("ADODB.RecordSet")

emailIdQuery = Request.QueryString("emailID")

' guard: if ID is numeric use it as number, else as string (original code used quoted string)
Dim sqlWhere
If IsNumeric(emailIdQuery) Then
  sqlWhere = " WHERE ID = " & CLng(emailIdQuery)
Else
  sqlWhere = " WHERE ID = '" & Replace(emailIdQuery & "","'","''") & "'"
End If

rsDB.Open "SELECT * FROM emails.messages" & sqlWhere, emailConn, 1, 3
If Not rsDB.EOF Then
  emailID           = rsDB("ID")
  emailTo           = rsDB("to")
  emailFrom         = rsDB("from")
  emailFromName     = rsDB("fromName")
  emailSubject      = rsDB("subject")
  emailMessage      = rsDB("message")
  ' Handle possible NULLs for dates
  If IsNull(rsDB("addedToQueue")) Then
    emailaddedToQueue = ""
  Else
    emailaddedToQueue = SafeDateStr(rsDB("addedToQueue"))
  End If

  If IsNull(rsDB("sent")) Then
    emailSent = ""
  Else
    emailSent = SafeDateStr(rsDB("sent"))
  End If

  emailAttachment   = rsDB("attachment")
End If
rsDB.Close
Set rsDB = Nothing

attachFlag = ""
emailAttachmentFilename = ""
If Not IsNull(emailAttachment) And (emailAttachment <> "") Then
  emailAttachmentArray = Split(emailAttachment, "/")
  ' Use the last path segment safely
  If UBound(emailAttachmentArray) >= 0 Then
    emailAttachmentFilename = emailAttachmentArray(UBound(emailAttachmentArray))
  End If
  attachFlag = "1"
End If
%>
<!doctype html>
<html>
<head>
<meta charset="utf-8">
<title>System Emails</title>
<!-- jQuery (necessary for Bootstrap's JavaScript plugins) -->
<script src="https://ajax.googleapis.com/ajax/libs/jquery/1.11.3/jquery.min.js"></script>

<!-- Bootstrap -->
<link href="/Scripts/bootstrap/css/bootstrap.min.css" rel="stylesheet">
<script src="/Scripts/bootstrap/js/bootstrap.min.js"></script>

<style>
/* keep your styles here if needed */
</style>
</head>

<body>
<div class="container-fluid">
  <div class="row" style="background-color:#eee;">
    <div class="col-md-6" style="background-color:#eee; padding-top:5px;">
      <p class="text-left" style="margin-bottom:2px; padding-bottom:2px;">
        Emailed to:
        <strong><%=HtmlOrNbsp(emailTo)%></strong><br>
        Added to Queue:
        <strong>
          <% If emailaddedToQueue = "" Then %>&nbsp;<% Else %><%=emailaddedToQueue%><% End If %>
        </strong>
        &nbsp; Sent:
        <strong>
          <% If emailSent = "" Then %>&nbsp;<% Else %><%=emailSent%><% End If %>
        </strong>
      </p>
    </div>

    <div class="col-md-6" style="background-color:#eee; padding-top:5px;">
      <% If emailAttachment <> "" Then
          Dim attachmentDays, cutoffDate, cutoffDateFormatted, daysAfterEmailSent
          attachmentDays = 30

          ' Only compute age if we have a valid sent date
          If (emailSent <> "") Then
            cutoffDate = DateAdd("d", attachmentDays, emailSent)
            cutoffDate = FormatDateTime(cutoffDate, 0)
            cutoffDateFormatted = formatDateV2("%Y-%m-%j %g:%i:%s", UDate(cutoffDate))
            daysAfterEmailSent = DateDiff("d", emailSent, Date)
          Else
            daysAfterEmailSent = 99999 ' treat as too old / unknown
          End If

          If daysAfterEmailSent < 30 Then
            emailAttachmentFilename = "<a href='" & emailAttachment & "' target='_blank'>" & emailAttachmentFilename & "</a>"
          End If

          Response.Write("<p class='text-right' style='margin-bottom:2px; padding-bottom:2px;'>Attachment: " & emailAttachmentFilename & "<br>")
          Response.Write("<span class='small'><em>Email attachments only available for download for 30 days after being sent</em></span></p>")
        End If %>
    </div>
  </div>
</div>

<nav class="navbar navbar-default">
  <div class="container-fluid">
    <div class="navbar-header">
      <button type="button" class="navbar-toggle collapsed" data-toggle="collapse"
              data-target="#bs-example-navbar-collapse-1" aria-expanded="false">
        <span class="sr-only">Toggle navigation</span>
        <span class="icon-bar"></span>
        <span class="icon-bar"></span>
        <span class="icon-bar"></span>
      </button>
    </div>

    <div class="collapse navbar-collapse" id="bs-example-navbar-collapse-1">
      <form class="navbar-form navbar-left" role="search" id="myForm">
        <input type="hidden" id="emailID" name="emailID" value="<%=emailID%>">
        <input type="hidden" id="attachmentAgeOK" name="attachmentAgeOK"
               value="<% If (emailSent <> "") And (DateDiff("d", emailSent, Date) < 30) Then Response.Write "Yes" Else Response.Write "" End If %>">
        <div class="form-group">
          <input type="text" name="emailTo" id="emailTo" class="form-control"
                 value="<%=HtmlOrNbsp(emailTo)%>" style="width:300px;">
          <button type="button" id="btnSend1" class="btn btn-default btn-primary">Send</button>
        </div>
      </form>

      <form class="navbar-form navbar-right">
        <div class="form-group">
          <button type="button" id="btnSend2" class="btn btn-default">
            Send to tech@connectiveleadership.com
          </button>
        </div>
      </form>
    </div><!-- /.navbar-collapse -->
  </div><!-- /.container-fluid -->
</nav>

<iframe src="email_View.asp?emailID=<%=emailID%>" width="1050px" height="520px" frameborder="0"></iframe>

<script>
  $("#btnSend1").click(function () {
    $(".btn").blur();
    sendEmail();
  });

  $("#btnSend2").click(function () {
    $(".btn").blur();
    $("#emailTo").val("tech@connectiveleadership.com");
    sendEmail();
  });

  function sendEmail() {
    $.ajax({
      type: "POST",
      url: "email_Send.asp",
      data: $("#myForm").serialize(),
      cache: false,
      dataType: "html",
      success: function () {
        alert("Email Sent!");
      },
      error: function () {
        alert("There was a problem sending the email.");
      }
    });
    return false;
  }
</script>

</body>
</html>
