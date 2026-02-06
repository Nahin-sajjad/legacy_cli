<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=utf-8" />
<title>Untitled Document</title>
</head>

<body>
<%
pdfLink = "<a href='results1.asp?type=print&passLevel=" & passLevel & "&view=true&lastName=" & replace(lastName,"'","%27") & "&ID=" & ID & "' target='_blank'><img src='../images/system/icon_doctype_pdf.gif' width='18' height='18' alt='Create PDF of the narrative text and graph' border='0'></a>"

response.write(pdfLink)
%>               

</body>
</html>
