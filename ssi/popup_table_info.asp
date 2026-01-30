<%
'	Ver 3.0 9/20/2006
'	All code property of Relief in the World
'	Not to be reused without written permission from relief@reliefintheworld.com
'	Component version 2.0 5/10/2006

'	<!--#include file='ssi/popup_table_info.asp'-->

	tableName = Request.QueryString("tableName")

'	init sub routine vars
	dim fieldInfo(3,5)
	dbConn = "" ' db connection string
	dbName = "" ' db name
	idField = "" ' autonumber field in table
	pageSingle = "" ' heading for popup windows
	pageMultiple = "" ' heading for popup windows
	fieldInfo(1,0) = "" ' field name
	fieldInfo(1,1) = 0 ' table cell width
	fieldInfo(1,2) = "" ' field value
	fieldInfo(1,3) = "" ' _edit.asp field title
	fieldInfo(1,4) = 0 '	maxLength of field
	fieldInfo(1,5) = 0 '	characters required for field
	fieldCount = 0
	SQL = ""
	tableWidth = 0
	noTable = false
	categoryName = ""

	select case tableName
		case "category"
			dbConn = productsConn
			idField = "catID"
			pageSingle = "Category"
			pageMultiple = "Categories"
			frameNameIcon = "category"
			fieldInfo(1,0) = "categoryName"
			fieldInfo(1,1) = 200
			fieldInfo(1,2) = ""
			fieldInfo(1,3) = "Category"
			fieldInfo(1,4) = 35
			fieldInfo(1,5) = 3
			fieldCount = 1
			SQL = "SELECT category.catID,category.activeRecord, category.categoryName FROM products.category ORDER BY categoryName"
			tableWidth = 220
				
		case "departments" ' not used 2/9/7
			dbConn = productsConn
			idField = "depID"
			pageSingle = "Department"
			pageMultiple = "Departments"
			fieldInfo(1,0) = "departmentName"
			fieldInfo(1,1) = 200
			fieldInfo(1,2) = ""
			fieldInfo(1,3) = "Departments"
			fieldInfo(1,4) = 35
			fieldInfo(1,5) = 3
			fieldCount = 1
			SQL = "SELECT departments.depID, departments.activeRecord, departments.departmentName FROM products.departments ORDER BY departmentName"
			tableWidth = 220
				
		case "manufacturers" ' not used 2/9/7
			dbConn = productsConn
			idField = "manID"
			pageSingle = "Manufacturer"
			pageMultiple = "Manufacturers"
			fieldInfo(1,0) = "manName"
			fieldInfo(1,1) = 200
			fieldInfo(1,2) = ""
			fieldInfo(1,3) = "Manufacturers"
			fieldInfo(1,4) = 50
			fieldInfo(1,5) = 2
			fieldCount = 1
			SQL = "SELECT manufacturers.manID, manufacturers.activeRecord, manufacturers.manName FROM products.manufacturers ORDER BY manName"
			tableWidth = 220
		
		case "suppliers"
			dbConn = productsConn
			idField = "supplierID"
			pageSingle = "Supplier"
			pageMultiple = "Suppliers"
			fieldInfo(1,0) = "supplierName"
			fieldInfo(1,1) = 200
			fieldInfo(1,2) = ""
			fieldInfo(1,3) = "Suppliers"
			fieldInfo(1,4) = 50
			fieldInfo(1,5) = 2
			fieldCount = 1
			SQL = "SELECT suppliers.supplierID, suppliers.activeRecord, suppliers.supplierName FROM products.suppliers ORDER BY supplierName"
			tableWidth = 220
				
		case "docTypes"
			dbConn = recordsConn
			dbName = "records"
			idField = "docTypeID"
			pageSingle = "Document type"
			pageMultiple = "Document types"
			frameNameIcon = "documents"
			fieldInfo(1,0) = "docTypeName"
			fieldInfo(1,1) = 200
			fieldInfo(1,2) = ""
			fieldInfo(1,3) = "Document types"
			fieldInfo(1,4) = 20
			fieldInfo(1,5) = 3
			fieldCount = 1
			SQL = "SELECT docTypes.docTypeID, docTypes.activeRecord, docTypes.docTypeName FROM records.docTypes ORDER BY docTypeID"
			tableWidth = 220
		
							
		case "linkTypes"
			dbConn = recordsConn
			idField = "linkTypeID"
			pageSingle = "Link type"
			pageMultiple = "Link types"
			frameNameIcon = "links"
			fieldInfo(1,0) = "linkTypeName"
			fieldInfo(1,1) = 200
			fieldInfo(1,2) = ""
			fieldInfo(1,3) = "Link types"
			fieldInfo(1,4) = 50
			fieldInfo(1,5) = 3
			fieldCount = 1
			SQL = "SELECT linkTypes.linkTypeID, linkTypes.activeRecord, linkTypes.linkTypeName FROM records.linkTypes ORDER BY linkTypeID"
			tableWidth = 220


		case "keywords"
			dbConn = keywordsConn
			idField = "keywordID"
			pageSingle = "Keyword Phrase"
			pageMultiple = "Keyword Phrases"
			frameNameIcon = "keywords"
			fieldInfo(1,0) = "keyword"
			fieldInfo(1,1) = 200
			fieldInfo(1,2) = ""
			fieldInfo(1,3) = "Keywords"
			fieldInfo(1,4) = 30
			fieldInfo(1,5) = 3
			fieldCount = 1
			SQL = "SELECT keywords.keywordID, keywords.activeRecord, keywords.keyword FROM keywords.keywords ORDER BY keyword"
			tableWidth = 220
			
			
		case else
			noTable = true
	end select
%>
	
