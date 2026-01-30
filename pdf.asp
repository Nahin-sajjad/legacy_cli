<!--#include file="fpdf/fpdf.asp"-->
<%
Set pdf=CreateJsObject("FPDF")
pdf.CreatePDF
pdf.SetPath("FPDF/fpdf/")
pdf.Image "images/3dbook_art_of.jpg",10,10,40
pdf.SetFont "Arial","B",16
pdf.Open()
pdf.AddPage()
pdf.Cell 40,10,"<img src='images/book.jpg'>Hello, world!"
pdf.Write 9,"This is a link","http://www.google.com"
pdf.Close()
pdf.Output


pdf.SetFont "Times","U",18
pdf.SetTextColor 65,105,225

pdf.SetTitle "The title"
pdf.SetAuthor "The name of the author"
pdf.SetSubject "The subject"
pdf.SetKeywords "The list of keywords"
pdf.SetCreator "The name of the creator"
%>