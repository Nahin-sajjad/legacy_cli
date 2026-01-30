<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Strict//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-strict.dtd">
<!--
Design by Free CSS Templates
http://www.freecsstemplates.org
Released for free under a Creative Commons Attribution 2.5 License
-->

<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title>Endorsements</title>
<meta name="keywords" content="" />
<meta name="description" content="" />
<style type="text/css">
<!--
.style1 {color: #999999}
-->
</style>
</head>
<body>
		<div style="padding: 20px;">
			<h2>Lottery Results</h2>
<!--#include virtual='/ssi/dbconn.asp'-->
		<%
'Dimension variables
'Dim adoCon			'Holds the Database Connection Object
Dim rsevent10		'Holds the recordset for the records in the database
Dim strSQL			'Holds the SQL query to query the database
Dim strCount		'Holds the Recordset Count

 	'Create an ADO connection object
'Set adoCon = Server.CreateObject("ADODB.Connection")

 	'Set an active connection to the Connection object using a DSN-less connection
'adoCon.Open "DRIVER={Microsoft Access Driver (*.mdb)}; DBQ=D:\inetpub\ConnectiveLeadership\_private\testimonials.mdb"
'testimonialsPath = Server.MapPath("/_private/testimonials.mdb")
'testimonialsConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & testimonialsPath & ";"
testimonialsConn = "Driver=" & sDriver & ";Server=" & sServer & ";Database=" & "testimonials" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"

 	'Create an ADO recordset object
Set rs_endorsements= Server.CreateObject("ADODB.Recordset")

 	'Initialise the strSQL variable with an SQL statement to query the database
strSQL = "SELECT endorsements.ID, endorsements.Title, endorsements.Testimonial FROM endorsements ORDER BY (ID)"

 	'Open the recordset with the SQL query
'rs_endorsements.Open strSQL, adoCon
rs_endorsements.Open strSQL, testimonialsConn

strCount = 0
While NOT rs_endorsements.EOF AND NOT rs_endorsements.BOF
strCount = strCount + 1
rs_endorsements.MoveNext()
Wend

rs_endorsements.Close
%>
<div class="lotto_table">
<%
'rs_endorsements.Open strSQL, adoCon
rs_endorsements.Open strSQL, testimonialsConn

Response.Write ("<p><table border=""0"" width=""510px"" cellpadding=""2"" cellspacing=""0""><tr><td></td><td></td></tr><tr>")

'Loop through the recordset
Do While not rs_endorsements.EOF

    'Write the HTML to display the current record in the recordset
    Response.Write ("<td>")
    Response.Write (rs_endorsements("Testimonial"))
    Response.Write ("</td><tr><td><b>")
    Response.Write (rs_endorsements("Title"))
    Response.Write ("</b></td></tr><td>")
    Response.Write ("</td></tr>")

    'Move to the next record in the recordset
    rs_endorsements.MoveNext

Loop

Response.Write ("</table>")

 	'Reset server objects
rs_endorsements.Close
Set rs_endorsementsTrips = Nothing
'Set adoCon = Nothing
%>
			</div>
		</div>
	</div>
</body>
</html>