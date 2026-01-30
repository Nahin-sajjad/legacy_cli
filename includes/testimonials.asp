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
testimonialsPath = Server.MapPath("/_private/testimonials.mdb")
'testimonialsConn = "Provider=Microsoft.Jet.OLEDB.4.0;" & "Data Source=" & testimonialsPath & ";"
testimonialsConn = "Driver=" & sDriver & ";Server=" & sServer & ";Database=" & "testimonials" & ";UID=" & sUser & ";PWD=" & sPassword & ";Option=3;"

 	'Create an ADO recordset object
Set rs_endorsements= Server.CreateObject("ADODB.Recordset")

 	'Initialise the strSQL variable with an SQL statement to query the database
strSQL = "SELECT endorsements.ID, endorsements.Title, endorsements.Testimonial, endorsements.Extra FROM endorsements ORDER BY (ID)"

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
<%
'rs_endorsements.Open strSQL, adoCon
rs_endorsements.Open strSQL, testimonialsConn


'Loop through the recordset
Do While not rs_endorsements.EOF

    'Write the HTML to display the current record in the recordset
    Response.Write ("<p>")
    Response.Write (rs_endorsements("Testimonial"))
    Response.Write ("<br><strong>")
    Response.Write (rs_endorsements("Extra"))
    Response.Write (rs_endorsements("Title"))
    Response.Write ("</strong><hr />")

    'Move to the next record in the recordset
    rs_endorsements.MoveNext

Loop


 	'Reset server objects
rs_endorsements.Close
Set rs_endorsements = Nothing
'Set adoCon = Nothing
%>
