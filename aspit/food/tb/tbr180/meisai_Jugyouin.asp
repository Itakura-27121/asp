<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../tbr180/const.asp"-->
<%
'************************************************************************
'*  ファイル名　　: meisai_Jugyouin.asp
'*  機能概要　　　: 明細部従業員セレクト取得
'*  備考　　　　　:
'*  更新履歴　　　: Rev 12.7.20 新規作成 by 神田
'************************************************************************
Dim xIdx
Dim xSql
Dim xTableName

	
	'--------------------------------------------------------
	' 引継値取得
	'--------------------------------------------------------
	apstrSessionId     = CStr(Trim(Request("SessionId")))
	apstrCreateDate    = CStr(Trim(Request("CreateDate")))
	apstrMeisaiTenpoCd = CStr(Trim(Request("selMeisaiTenpo")))
	apstrKensakuJouken = CStr(Trim(Request("rdoKensakuType")))	'検索条件[1:実績/2:打刻詳細]

	If apstrKensakuJouken = "1" Then
		xTableName = "SVB_ﾀｲﾑｶｰﾄﾞ"
	Else
		xTableName = "SVB_ﾀｲﾑｶｰﾄﾞ2"
	End If

	'--------------------------------------------------------
	' 表示店舗リスト取得
	'--------------------------------------------------------
	xSql = ""
	xSql = xSql & " SELECT 社員CD "
	xSql = xSql & "      , 氏名 "
	xSql = xSql & "   FROM " & xTableName
	xSql = xSql & "  WHERE SESSIONID = '" & apstrSessionId & "'"
	xSql = xSql & "    AND 作成日時 = '" & apstrCreateDate & "'"
	xSql = xSql & "    AND 企業CD = " & CLng(Left(apstrMeisaiTenpoCd,8))
	xSql = xSql & "    AND 店舗CD = " & CLng(Right(apstrMeisaiTenpoCd,4))
	xSql = xSql & "  GROUP BY 社員CD,氏名 "
	xSql = xSql & "  ORDER BY 社員CD "
	Select Case cfMkArraySearchData(xSql, aplngMeisaiJugyouinCnt, apstrMeisaiJugyouinList, True)
		Case SQL_NG
			Call csOutputLogTxt(err.number, "(meisai_Jugyouin.asp):" & err.Description & "【SQL】" & xSql, "Error",SESSION("PROCID"))
			apintErrCd = P_CON_ERR_DB_ERROR
			Response.End
	End Select
	
	'--------------------------------------------------------
	' HTML作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	Dim xSelected
	xSelected = ""
	If aplngMeisaiJugyouinCnt > 0 Then
		For xIdx = 0 To UBound(apstrMeisaiJugyouinList, 2)
			If xIdx = UBound(apstrMeisaiJugyouinList, 2) And CStr(Request("btnPrevFlg")) <> "" Then
				xSelected = "selected"
			End If
%>
<option value="<%= apstrMeisaiJugyouinList(0, xIdx)%>" <%=xSelected%>><%= apstrMeisaiJugyouinList(1, xIdx)%></option>
<%
		Next
	End If


	'JavaScript読込
	Call asJavaScript_MeisaiJugyouin
%>