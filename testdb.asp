<%@ Language=VBScript %>
<% 
Response.ContentType = "text/plain"
Response.Buffer = True
On Error Resume Next
%>
<!--#include virtual="/ssi/dbconn.asp"-->
<%
Response.Write "=============================================" & vbCrLf
Response.Write "COMPREHENSIVE DATABASE CONNECTION TEST" & vbCrLf
Response.Write "Test Date: " & Now() & vbCrLf
Response.Write "=============================================" & vbCrLf & vbCrLf

' Test if dbconn.asp was included successfully
Response.Write "1. DBConn.ASP INCLUDE TEST:" & vbCrLf
If IsEmpty(sConnectionString) Or sConnectionString = "" Then
    Response.Write "   ❌ FAILED: sConnectionString not defined" & vbCrLf
Else
    Response.Write "   ✅ SUCCESS: sConnectionString is defined" & vbCrLf
    Response.Write "   Connection String Base: " & Left(sConnectionString, 50) & "..." & vbCrLf & vbCrLf
End If

' Array of all database connections to test
Dim databases, dbNames, i
databases = Array(adminConn, assetConn, codesConn, comConn, emailConn, instConn, _
                 jobseekersConn, keywordsConn, languageConn, linkedinConn, logConn, _
                 productsConn, recordsConn, statsConn, userInvConn)
                 
dbNames = Array("admin", "asset", "codes", "composites", "emails", "instruments", _
               "jobseekers", "keywords", "language", "linkedin", "log", _
               "products", "records", "stats", "userinv")

Dim cn, rs, sql, dbCount, successCount
dbCount = 0
successCount = 0

Response.Write "2. INDIVIDUAL DATABASE TESTS:" & vbCrLf
Response.Write "---------------------------------------------" & vbCrLf

For i = 0 To UBound(databases)
    dbCount = dbCount + 1
    Response.Write dbNames(i) & ":" & vbCrLf
    
    ' Test connection
    Set cn = Server.CreateObject("ADODB.Connection")
    cn.ConnectionTimeout = 10
    cn.Open databases(i)
    
    If Err.Number <> 0 Then
        Response.Write "   ❌ CONNECTION FAILED: " & Err.Description & vbCrLf
        Err.Clear
    Else
        ' Test query
        On Error Resume Next
        sql = "SELECT DB_NAME() as dbname, @@SERVERNAME as servername, COUNT(*) as table_count FROM INFORMATION_SCHEMA.TABLES"
        Set rs = cn.Execute(sql)
        
        If Err.Number <> 0 Then
            Response.Write "   ⚠ CONNECTED but QUERY FAILED: " & Err.Description & vbCrLf
            Err.Clear
        Else
            Response.Write "   ✅ CONNECTED: " & rs("dbname") & " on " & rs("servername") & vbCrLf
            Response.Write "   📊 Tables in database: " & rs("table_count") & vbCrLf
            successCount = successCount + 1
            rs.Close
        End If
        
        cn.Close
    End If
    
    Set cn = Nothing
    Set rs = Nothing
    Response.Write vbCrLf
Next

Response.Write "=============================================" & vbCrLf
Response.Write "SUMMARY:" & vbCrLf
Response.Write "---------------------------------------------" & vbCrLf
Response.Write "Total databases configured: " & dbCount & vbCrLf
Response.Write "Successful connections: " & successCount & vbCrLf
Response.Write "Failed connections: " & (dbCount - successCount) & vbCrLf

If successCount = dbCount Then
    Response.Write "🎉 ALL DATABASE CONNECTIONS SUCCESSFUL!" & vbCrLf
ElseIf successCount = 0 Then
    Response.Write "💥 ALL DATABASE CONNECTIONS FAILED!" & vbCrLf
Else
    Response.Write "⚠ SOME DATABASE CONNECTIONS FAILED!" & vbCrLf
End If

' Test specific table access for critical databases
Response.Write vbCrLf & "3. CRITICAL TABLE ACCESS TESTS:" & vbCrLf
Response.Write "---------------------------------------------" & vbCrLf

' Test stats database tables (since we just created them)
If successCount > 0 Then
    Set cn = Server.CreateObject("ADODB.Connection")
    cn.Open statsConn
    
    If Err.Number = 0 Then
        ' Test stats table
        sql = "SELECT COUNT(*) as rec_count FROM dbo.stats"
        Set rs = cn.Execute(sql)
        Response.Write "stats table: " & rs("rec_count") & " records" & vbCrLf
        rs.Close
        
        ' Test monthlyData table  
        sql = "SELECT COUNT(*) as rec_count FROM dbo.monthlyData"
        Set rs = cn.Execute(sql)
        Response.Write "monthlyData table: " & rs("rec_count") & " records" & vbCrLf
        rs.Close
        
        cn.Close
    End If
    Set cn = Nothing
End If

' Test language database (known working)
If successCount > 0 Then
    Set cn = Server.CreateObject("ADODB.Connection")
    cn.Open languageConn
    
    If Err.Number = 0 Then
        sql = "SELECT COUNT(*) as rec_count FROM foreign_text"
        Set rs = cn.Execute(sql)
        Response.Write "foreign_text table: " & rs("rec_count") & " records" & vbCrLf
        rs.Close
        cn.Close
    End If
    Set cn = Nothing
End If
%>