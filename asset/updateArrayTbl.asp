<!--#include virtual='/ssi/dbconn.asp'-->
<!--#include virtual='/ssi/functions_extras.asp'-->

<%
	if not session("assetAllowed") and not session("assetTaskAllowed") and not session("assetPosAllowed") then Response.Redirect("../instruments/login_inventory.asp?task=logout")
	dim sqlarray(), err

	'====== arraypos table ======'
	'err=execSQL("drop table arraypos")
	'err=execSQL("create table arraypos (arrayID long, y1 yesno, y2 yesno, y3 yesno, y4 yesno, y5 yesno, y6 yesno, y7 yesno, y8 yesno, y9 yesno, CONSTRAINT pk_arrayPosID PRIMARY KEY (arrayID))")
	err=execSQL("delete from arraypos")
	if err=0 then
		redim sqlarray(67)
		sqlarray(1)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (1,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(2)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (2,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(3)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (3,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(4)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (4,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE)"
		sqlarray(5)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (5,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(6)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (6,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(7)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (7,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(8)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (8,TRUE,TRUE,FALSE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(9)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (9,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(10)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (10,FALSE,FALSE,FALSE,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(11)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (11,FALSE,FALSE,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(12)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (12,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,FALSE,FALSE)"
		sqlarray(13)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (13,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,FALSE,FALSE)"
		sqlarray(14)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (14,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,FALSE,FALSE,FALSE)"
		sqlarray(15)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (15,FALSE,FALSE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE,FALSE)"
		sqlarray(16)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (16,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,FALSE,FALSE,FALSE)"
		sqlarray(17)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (17,FALSE,FALSE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE)"
		sqlarray(18)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (18,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE)"
		sqlarray(19)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (19,TRUE,FALSE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE)"
		sqlarray(20)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (20,TRUE,FALSE,FALSE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE)"
		sqlarray(21)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (21,TRUE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(22)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (22,TRUE,FALSE,TRUE,TRUE,FALSE,TRUE,FALSE,FALSE,FALSE)"
		sqlarray(23)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (23,FALSE,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(24)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (24,FALSE,FALSE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE)"
		sqlarray(25)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (25,TRUE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(26)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (26,TRUE,FALSE,FALSE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE)"
		sqlarray(27)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (27,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(28)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (28,FALSE,FALSE,FALSE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(29)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (29,FALSE,FALSE,FALSE,FALSE,FALSE,TRUE,FALSE,FALSE,TRUE)"
		sqlarray(30)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (30,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(31)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (31,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(32)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (32,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(33)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (33,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(34)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (34,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(35)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (35,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(36)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (36,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(37)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (37,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(38)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (38,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(39)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (39,TRUE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(40)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (40,FALSE,FALSE,FALSE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(41)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (41,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,TRUE)"
		sqlarray(42)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (42,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(43)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (43,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(44)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (44,FALSE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(45)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (45,FALSE,FALSE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(46)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (46,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(47)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (47,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,FALSE,FALSE)"
		sqlarray(48)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (48,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,FALSE,FALSE)"
		sqlarray(49)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (49,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,TRUE)"
		sqlarray(50)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (50,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE)"
		sqlarray(51)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (51,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,TRUE,TRUE)"
		sqlarray(52)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (52,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,TRUE,FALSE)"
		sqlarray(53)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (53,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE)"
		sqlarray(54)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (54,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE)"
		sqlarray(55)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (55,FALSE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(56)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (56,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,TRUE)"
		sqlarray(57)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (57,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(58)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (58,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(59)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (59,TRUE,FALSE,FALSE,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(60)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (60,TRUE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(61)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (61,TRUE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(62)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (62,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(63)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (63,TRUE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(64)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (64,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,FALSE)"
		sqlarray(65)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (65,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(66)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (66,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(67)="insert into arraypos (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (67,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		for i=1 to ubound(sqlarray)
			err=execSQL(sqlarray(i))
			if err <> 0 then exit for
		next
	end if
	if err=0 then Response.Write ("<br><font color=""green""><b>Completed arraypos - " & ubound(sqlarray) & " entries")

	'====== arraytask table ======'
	'err=execSQL("drop table arraytask")
	'err=execSQL("create table arraytask (arrayID long, y1 yesno, y2 yesno, y3 yesno, y4 yesno, y5 yesno, y6 yesno, y7 yesno, y8 yesno, y9 yesno, CONSTRAINT pk_arrayTaskID PRIMARY KEY (arrayID))")
	err=execSQL("delete from arraytask")
	if err=0 then
		redim sqlarray(76)
		sqlarray(1)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (1,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(2)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (2,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(3)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (3,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(4)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (4,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE)"
		sqlarray(5)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (5,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(6)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (6,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(7)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (7,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(8)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (8,TRUE,TRUE,FALSE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(9)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (9,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(10)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (10,FALSE,FALSE,FALSE,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(11)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (11,FALSE,FALSE,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(12)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (12,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,FALSE,FALSE)"
		sqlarray(13)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (13,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,FALSE,FALSE)"
		sqlarray(14)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (14,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,FALSE,FALSE,FALSE)"
		sqlarray(15)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (15,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(16)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (16,TRUE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(17)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (17,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(18)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (18,FALSE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(19)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (19,FALSE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(20)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (20,FALSE,FALSE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE,FALSE)"
		sqlarray(21)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (21,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,FALSE,FALSE,FALSE)"
		sqlarray(22)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (22,FALSE,FALSE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE)"
		sqlarray(23)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (23,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE)"
		sqlarray(24)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (24,TRUE,FALSE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE)"
		sqlarray(25)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (25,TRUE,FALSE,FALSE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE)"
		sqlarray(26)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (26,TRUE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(27)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (27,TRUE,FALSE,TRUE,TRUE,FALSE,TRUE,FALSE,FALSE,FALSE)"
		sqlarray(28)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (28,FALSE,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(29)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (29,FALSE,FALSE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE)"
		sqlarray(30)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (30,TRUE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(31)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (31,TRUE,FALSE,FALSE,TRUE,TRUE,FALSE,TRUE,TRUE,TRUE)"
		sqlarray(32)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (32,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(33)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (33,FALSE,FALSE,FALSE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(34)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (34,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(35)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (35,FALSE,FALSE,FALSE,FALSE,FALSE,TRUE,FALSE,FALSE,TRUE)"
		sqlarray(36)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (36,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(37)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (37,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(38)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (38,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(39)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (39,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(40)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (40,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(41)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (41,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(42)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (42,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(43)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (43,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(44)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (44,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(45)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (45,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(46)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (46,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(47)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (47,TRUE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(48)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (48,FALSE,FALSE,FALSE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(49)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (49,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,TRUE)"
		sqlarray(50)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (50,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(51)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (51,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(52)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (52,FALSE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(53)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (53,TRUE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE)"
		sqlarray(54)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (54,FALSE,FALSE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(55)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (55,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(56)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (56,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,FALSE,FALSE)"
		sqlarray(57)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (57,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,FALSE,FALSE)"
		sqlarray(58)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (58,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,TRUE)"
		sqlarray(59)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (59,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE)"
		sqlarray(60)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (60,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,TRUE,TRUE)"
		sqlarray(61)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (61,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,TRUE,FALSE)"
		sqlarray(62)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (62,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE)"
		sqlarray(63)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (63,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE)"
		sqlarray(64)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (64,FALSE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(65)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (65,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,TRUE)"
		sqlarray(66)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (66,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(67)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (67,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(68)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (68,TRUE,FALSE,FALSE,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(69)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (69,TRUE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(70)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (70,TRUE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(71)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (71,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(72)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (72,TRUE,FALSE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(73)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (73,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,FALSE,FALSE,FALSE)"
		sqlarray(74)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (74,TRUE,TRUE,TRUE,TRUE,TRUE,FALSE,TRUE,TRUE,FALSE)"
		sqlarray(75)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (75,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		sqlarray(76)="insert into arraytask (arrayID, y1, y2, y3, y4, y5, y6, y7, y8, y9) values (76,TRUE,FALSE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE,TRUE)"
		for i=1 to ubound(sqlarray)
			err=execSQL(sqlarray(i))
			if err <> 0 then exit for
		next
	end if
	if err=0 then Response.Write ("<br><font color=""green""><b>Completed arraytask - " & ubound(sqlarray) & " entries")

	function execSQL(sql)
		exit function 'comment out when using
		set rsDB = server.CreateObject("ADODB.Recordset")
		on error resume next
		'rsDB.Open sql,assetconn,1,3 'leave-commented-until-needed
		if err.number <> 0 then
			Response.Write ("<br><font color=""red""><b>SQL: " & sql  & "<br>" & Err.Description & "</b></font>")
			noerr=0
		end if
		execSQL=err.number
		rsDB.Close
		Set rsDB = Nothing
	end function
	
%>