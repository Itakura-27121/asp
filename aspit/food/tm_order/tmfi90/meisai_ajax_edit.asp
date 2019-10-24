<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../tmfi90/const.asp"-->
<!--#INCLUDE FILE="../tmfi90/default_vbs.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->


<%
'************************************************************************
'*  ƒtƒ@ƒCƒ‹–¼	: meisai_ajax_edit.asp
'*  ‹@”\ŠT—v	: “o˜^/XVˆ—Žž‚Ìajaxˆ—
'*  ”õl		: 
'*  XV—š—ð    : Rev 13.8.6 V‹Kì¬ by Œ´“c
'*              : Rev 15.4.2 includeC³ by ²“¡
'************************************************************************

	'¡•Ï”éŒ¾
	Dim apintMode					'•ÒWƒ‚[ƒh(0F“o˜^/1FXV)
	Dim apstrUserId					'ƒ†[ƒUID
	Dim apstrSysDate				'ƒVƒXƒeƒ€“ú•t
	
	Dim apstrMokutekiCd				'U‘Ö–Ú“ICD
	Dim apstrMokuteki				'U‘Ö–Ú“I
	Dim apstrKamokuSeigyo		    'U‘Öæ‰È–Ú§Œä
	Dim apstrKamokuCd			    'U‘Öæ‰È–ÚCD
	Dim apstrTenpoBumonSeigyo		'U‘Öæ“X•Ü•”–å§Œä
	Dim apstrTenpoCd				'U‘Öæ“X•ÜCD
	Dim apstrBumonCd				'U‘Öæ•”–åCD
	Dim apstrShiyouSeigyo			'U‘Ö–Ú“IŽg—p§Œä
	Dim apintTenpoCd	'“X•ÜCD
	
    Dim objBASP
	Dim apintActionRecCnt
	Dim apstrSql
	Dim apParameterList

	apstrUserId	       = Session("LogonId")
	apstrSysDate       = cfSetDatetime()

	'POST‚³‚ê‚½’l‚ðŽæ“¾
	Set objBASP = Server.CreateObject("BASP21")
    apstrLogName            = cfRequestToCStr("strLogName")
    apstrMokutekiCd         = cfRequestToCStr("hidMokutekiCd")
    apstrMokuteki           = cfRequestToCStrWithBASP("hidMokuteki",objBASP)
    apstrKamokuSeigyo       = cfRequestToCStr("hidKamokuSeigyo")
    apstrKamokuCd           = cfRequestToCStr("hidKamoku")
    apstrTenpoBumonSeigyo   = cfRequestToCStr("hidTenpoBumonSeigyo")
    apstrTenpoCd            = cfRequestToCStr("hidTenpo")
    apstrBumonCd            = cfRequestToCStr("hidBumon")
    apstrShiyouSeigyo       = cfRequestToCStr("hidShiyouSeigyo")
    apintMode               = cfRequestToCStr("hidMode")
    
   
	Set objBASP = Nothing


	'--------------------------------------------------
	' ƒZƒbƒVƒ‡ƒ“ƒ`ƒFƒbƒN
	'--------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	'--------------------------------------------------
	' DBÚ‘±
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If

	'--------------------------------------------------
	' XV‘ÎÛƒf[ƒ^ƒ`ƒFƒbƒN
	'--------------------------------------------------
	'ƒGƒ‰[ƒR[ƒhƒNƒŠƒA	
	apintDefault_ErrCd = 0

	Set apParameterList = New ParameterList

	Call asCheck_EditData

	'--------------------------------------------------
	' ƒf[ƒ^ˆ—ŽÀs
	'--------------------------------------------------
	Response.Clear()
	Select Case apintDefault_ErrCd
	Case SQL_SUCCESS
		objConn.BeginTrans
		
		'“X•ÜINDEX‚©‚ç“X•ÜCDŽæ“¾
	    apintTenpoCd = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngLogonKigyoCd, apstrLogonUserId, G_CON_TENPO_KBN_ALL, apstrStartDay, aplngLogonKigyoCd, apstrTenpoCd, apblnConst_DebugMode)
	    
		'SQLŽÀs
		Select Case CInt(apintMode)
		Case P_CON_LAYER_MODE_INSERT
			Call asInsertSql_Meisai
		Case P_CON_LAYER_MODE_UPDATE
			Call asUpdateSql_Meisai
		Case P_CON_LAYER_MODE_DELETE
			Call asDeleteSql_Meisai
		End Select
		
		If apintDefault_ErrCd = SQL_NG Then
		    Response.Write("err")
			objConn.RollbackTrans
		Else
			objConn.CommitTrans
		End If

		'L_ƒƒOo—Í
		Call csInsLog_Param(P_CON_INS_UPD_DEL, apstrSql, apParameterList, apintActionRecCnt)
		

	Case SQL_DATA_NONE
		'ƒf[ƒ^‚È‚µ
		Response.Write("data_none")
	Case SQL_NG
		'ƒGƒ‰[
		Response.Write("err")
	Case P_CON_INSERT_ERROR
		'Šù‚É“o˜^‚³‚ê‚Ä‚¢‚é
		Response.Write("insert_err")
	Case P_CON_UPDATE_ERROR
		'“o˜^‚³‚ê‚Ä‚¢‚È‚¢
		Response.Write("update_err")
	End Select

    Set apParameterList = Nothing
    
	'--------------------------------------------------
	' DBÚ‘±‰ðœ
	'--------------------------------------------------
	Call cfCloseDatabase

%>

<%
Sub asCheck_EditData()
'************************************************************************
'*  ŠÖ”–¼      : Sub asCheck_EditData() 
'*  ‹@”\ŠT—v    : “o˜^/XV‘ÎÛƒf[ƒ^ƒ`ƒFƒbƒN
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ð    : Rev 13.8.6 V‹Kì¬ by Œ´“c
'************************************************************************
	Dim xSql

	'ƒpƒ‰ƒ[ƒ^‚ÌƒNƒŠƒA
	apParameterList.Clear
	
	xSql = ""
	xSql = xSql & "SELECT"
	xSql = xSql & " [M_U‘Ö–Ú“I].[Šé‹ÆCD]"
	xSql = xSql & " FROM [M_U‘Ö–Ú“I] WITH(NOLOCK)"
	xSql = xSql & " WHERE [M_U‘Ö–Ú“I].[Šé‹ÆCD] = ?"
	Call apParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)
	xSql = xSql & " AND   [M_U‘Ö–Ú“I].[U‘Ö–Ú“ICD] = ?"
	Call apParameterList.AddNumeric(apstrMokutekiCd, 4, 0)

	'SQLŽÀs
	Select Case cfIsExistData_Param(xSql, apParameterList, "asCheck_EditData(meisai_ajax_edit.asp)" ,apstrLogName ,apblnConst_DebugMode)
		Case SQL_SUCCESS
			If CInt(apintMode) = P_CON_LAYER_MODE_INSERT Then
				apintDefault_ErrCd = P_CON_INSERT_ERROR
			End If
		Case SQL_DATA_NONE
			If CInt(apintMode) = P_CON_LAYER_MODE_UPDATE Or CInt(apintMode) = P_CON_LAYER_MODE_DELETE Then
				apintDefault_ErrCd = P_CON_UPDATE_ERROR
			End If
		Case SQL_NG
			apintDefault_ErrCd = SQL_NG
	End Select

End Sub
%>

<%
Sub asInsertSql_Meisai()

'************************************************************************
'*  ŠÖ”–¼      : Sub asInsertSql_Meisai() 
'*  ‹@”\ŠT—v    : “o˜^ˆ—
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ð    : Rev 13.8.6 V‹Kì¬ by Œ´“c
'************************************************************************
	Dim xSql
	
	'ƒpƒ‰ƒ[ƒ^‚ÌƒNƒŠƒA
	apParameterList.Clear
	
	apstrSql = ""
	apstrSql = apstrSql & " INSERT INTO M_U‘Ö–Ú“I "
	apstrSql = apstrSql & "            ( Šé‹ÆCD "
	apstrSql = apstrSql & "             ,U‘Ö–Ú“ICD "
	apstrSql = apstrSql & "             ,U‘Ö–Ú“I "
	apstrSql = apstrSql & "             ,U‘Öæ‰È–Ú§Œä "
	apstrSql = apstrSql & "             ,U‘Öæ‰È–ÚCD"
	apstrSql = apstrSql & "             ,U‘Öæ“X•Ü•”–å§Œä "
	apstrSql = apstrSql & "             ,U‘Öæ“X•ÜCD"
	apstrSql = apstrSql & "             ,U‘Öæ•”–åCD"
	apstrSql = apstrSql & "             ,U‘Ö–Ú“IŽg—p§Œä"
	apstrSql = apstrSql & "             ,Õ°»ÞID "
	apstrSql = apstrSql & "             ,XV“ú•t "
	apstrSql = apstrSql & "            ) " 
	apstrSql = apstrSql & " VALUES "
	apstrSql = apstrSql & "            ( " 
	apstrSql = apstrSql & "             ? " 
	Call apParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'Šé‹ÆCD
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddNumeric(apstrMokutekiCd, 4, 0)			'U‘Ö–Ú“ICD
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddVarchar(apstrMokuteki, 50)			    'U‘Ö–Ú“I
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddNumeric(apstrKamokuSeigyo, 1, 0)		'U‘Öæ‰È–Ú§Œä
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddNumeric(apstrKamokuCd, 4, 0)		    'U‘Öæ‰È–ÚCD
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddNumeric(apstrTenpoBumonSeigyo, 1, 0)	'U‘Öæ“X•Ü•”–å§Œä
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddNumeric(apintTenpoCd, 4, 0)		    	'U‘Öæ“X•ÜCD
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddNumeric(cfIIf(apstrBumonCd = "-1", "0", apstrBumonCd), 4, 0)			    'U‘Öæ•”–åCD
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddNumeric(apstrShiyouSeigyo, 1, 0)		'U‘Ö–Ú“IŽg—p§Œä
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddVarchar(apstrUserId, 8)	    			'Õ°»ÞID
	apstrSql = apstrSql & "             ,? " 
	Call apParameterList.AddVarchar(apstrSysDate, 19)			    'XV“ú•t
	apstrSql = apstrSql & "            ) " 
	
	'SQLŽÀs
	apintActionRecCnt = 0
	If Not(cfExecSql_Param(apstrSql, apParameterList, apintActionRecCnt, "asInsertSql_Meisai(meisai_ajax_edit.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = SQL_NG
	End If

End Sub
%>

<%
Sub asUpdateSql_Meisai()
'************************************************************************
'*  ŠÖ”–¼      : Sub asUpdateSql_Meisai() 
'*  ‹@”\ŠT—v    : XVˆ—
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ð    : Rev 13.8.6 V‹Kì¬ by Œ´“c
'************************************************************************
	Dim xSql
	
	'ƒpƒ‰ƒ[ƒ^‚ÌƒNƒŠƒA
	apParameterList.Clear
	
	apstrSql = ""
	apstrSql = apstrSql & " UPDATE [M_U‘Ö–Ú“I] "
	apstrSql = apstrSql & " SET "
    apstrSql = apstrSql & " [U‘Ö–Ú“I] = ? "
    Call apParameterList.AddVarchar(apstrMokuteki, 50)  			'U‘Ö–Ú“I
    apstrSql = apstrSql & ",[U‘Öæ‰È–Ú§Œä] = ? "
    Call apParameterList.AddNumeric(apstrKamokuSeigyo, 1, 0)		'U‘Öæ‰È–Ú§Œä
    apstrSql = apstrSql & ",[U‘Öæ‰È–ÚCD] = ? "
    Call apParameterList.AddNumeric(apstrKamokuCd, 4, 0)    		'U‘Öæ‰È–ÚCD
    apstrSql = apstrSql & ",[U‘Öæ“X•Ü•”–å§Œä] = ? "
    Call apParameterList.AddNumeric(apstrTenpoBumonSeigyo, 1, 0)	'U‘Öæ•”–å§Œä
    apstrSql = apstrSql & ",[U‘Öæ“X•ÜCD] = ? "
    Call apParameterList.AddNumeric(apintTenpoCd, 4, 0)     		'U‘Öæ“X•ÜCD
    apstrSql = apstrSql & ",[U‘Öæ•”–åCD] = ? "
	Call apParameterList.AddNumeric(cfIIf(apstrBumonCd = "-1", "0", apstrBumonCd), 4, 0)			    'U‘Öæ•”–åCD
    apstrSql = apstrSql & ",[U‘Ö–Ú“IŽg—p§Œä] = ? "
    Call apParameterList.AddNumeric(apstrShiyouSeigyo, 1, 0)		'U‘Ö–Ú“IŽg—p§Œä
    apstrSql = apstrSql & ",[Õ°»ÞID] = ? "
    Call apParameterList.AddVarchar(apstrUserId, 8)				    'Õ°»ÞID
    apstrSql = apstrSql & ",[XV“ú•t]  = ? "
    Call apParameterList.AddVarchar(apstrSysDate, 19)			    'XV“ú•t
    apstrSql = apstrSql & "  WHERE "
    apstrSql = apstrSql & " [Šé‹ÆCD] = ? "
    Call apParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'Šé‹ÆCD
    apstrSql = apstrSql & " AND [U‘Ö–Ú“ICD] = ? "
    Call apParameterList.AddNumeric(apstrMokutekiCd, 4, 0)		    'U‘Ö–Ú“ICD
	
	'SQLŽÀs
	apintActionRecCnt = 0
	If Not(cfExecSql_Param(apstrSql, apParameterList, apintActionRecCnt, "asUpdateSql_Meisai(meisai_ajax_edit.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = SQL_NG
	End If
    
End Sub
%>

<%
Sub asDeleteSql_Meisai()
'************************************************************************
'*  ŠÖ”–¼      : Sub asDeleteSql_Meisai() 
'*  ‹@”\ŠT—v    : íœˆ—
'*  ˆø”        : –³‚µ
'*  ”õl        :
'*  XV—š—ð    : Rev 13.8.6 V‹Kì¬ by Œ´“c
'************************************************************************
	Dim xSql
	
	'ƒpƒ‰ƒ[ƒ^‚ÌƒNƒŠƒA
	apParameterList.Clear
	
	apstrSql = ""
	apstrSql = apstrSql & " DELETE FROM [M_U‘Ö–Ú“I] "
	apstrSql = apstrSql & " WHERE "
	apstrSql = apstrSql & " [Šé‹ÆCD] = ? "
    Call apParameterList.AddNumeric(aplngLogonKigyoCd, 8, 0)		'Šé‹ÆCD
    apstrSql = apstrSql & " AND [U‘Ö–Ú“ICD] = ? "
    Call apParameterList.AddNumeric(apstrMokutekiCd, 4, 0)		    'U‘Ö–Ú“ICD
	
	'SQLŽÀs
	apintActionRecCnt = 0
	If Not(cfExecSql_Param(apstrSql, apParameterList, apintActionRecCnt, "asDeleteSql_Meisai(meisai_ajax_edit.asp)", apstrLogName, apblnConst_DebugMode)) Then
		apintDefault_ErrCd = SQL_NG
	End If

End Sub
%>
