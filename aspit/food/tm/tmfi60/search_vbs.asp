<%@ Language=VBScript %>
<% Option Explicit %>
<!-- search_vbs.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../tmfi60/common_vbs.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<%
'************************************************************************
'*	ファイル名		: search_vbs.asp
'*	機能概要		: 納品先検索画面の検索処理
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'************************************************************************
Dim apSearchMaster_Houkou		'検索方向
Dim apSearchMaster_DispMaxCnt	'表示件数
Dim apSearchMaster_RcdNumber	'レコードナンバー
Dim apSearchMasterCnt			'納品先件数
Dim apSearchMasterTbl()			'納品先データ
Dim apSearchMaster_Result

Dim apSearchMaster_DispType		'表示

	'セッションチェック
	If Not(cfSessionCheck_t) Then
	Else
		xStr = afGetSearchMasterSql()
		
		'SQL実行
		apSearchMaster_Result = cfMkSearchTbl(xStr, _
											apSearchMaster_Houkou, _
											apSearchMaster_DispMaxCnt, _
											apSearchMaster_RcdNumber, _
											apSearchMasterCnt, _
											apSearchMasterTbl, _
											True)
		Select Case apSearchMaster_Result
		Case SQL_DATA_NONE
			Call asSearchMaster_MessageHtml(MSG_INF007)
		Case SQL_DATA_DEL
			Call asSearchMaster_MessageHtml(MSG_ERR002)
		Case SQL_NG
			apstrDetail = "afGetSearchMaster(search_vbs.asp):" & err.Description & "【SQL】" & xStr
			Call csOutputLogTxt(err.number, apstrDetail, "Error", SESSION("PROCID"))
			Call asSearchMaster_MessageHtml(MSG_ERR001)
		Case Else
	
			'--- 納品先検索画面の検索結果用のASPファイルをインクルード
%>
			<!--#INCLUDE FILE="list.asp"-->
<%
		End Select
	End If

Function afGetSearchMasterSql()
'************************************************************************
'*	関数名			: Function afGetSearchMasterSql
'*	機能概要		: 納品先検索SQLを取得
'*	引数			: なし
'*  戻り値			: 納品先検索SQL
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'*	　　　　		: Rev 13.6.22 ｾﾝﾀｰﾌｨｰ対応 by 酒匂
'************************************************************************
Dim xKigyoCd
Dim xCodeFrom
Dim xCodeTo
Dim xCodeType
Dim xName
Dim xNameType
Dim xCenterFee
Dim objBASP

Dim xTenpoCd	'店舗CD
Dim xBumonCd	'部門CD
    
    'ｻｰﾊﾞとﾛｰｶﾙで、以下の記述を使い分け(上がｻｰﾊﾞ、下がﾛｰｶﾙ)
    'xName						= objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	'xName						= Trim(CStr(Request("Name")))
    Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	xKigyoCd                    = Trim(CStr(Request("KigyoCd")))
	xCodeFrom					= Trim(CStr(Request("CodeFrom")))
	xCodeTo						= Trim(CStr(Request("CodeTo")))
	xCodeType					= Trim(CStr(Request("CodeType")))
	xName						= objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	xNameType					= Trim(CStr(Request("NameType")))
	xCenterFee					= Trim(CStr(Request("CenterFee")))
	apSearchMaster_DispMaxCnt	= Trim(CStr(Request("DispMaxCnt")))
	apSearchMaster_Houkou		= Trim(CStr(Request("Houkou")))
	apSearchMaster_RcdNumber	= Trim(CStr(Request("RcdNumber")))

	apSearchMaster_DispType     = Trim(CStr(Request("DispType")))
	xTenpoCd                    = Trim(CStr(Request("TenpoCd")))
	xBumonCd                    = Trim(CStr(Request("BumonCd")))

	'SQL文作成
	xStr = ""
	
	If apSearchMaster_DispType = P_CON_DISP_T_BUMON Or apSearchMaster_DispType = P_CON_DISP_T_NOHIN Then
		xStr = xStr & " SELECT"
		xStr = xStr & " 	M_店舗.企業CD,"
		xStr = xStr & " 	M_店舗.店舗CD,"
		xStr = xStr & " 	M_店舗.店舗名称,"
		xStr = xStr & " 	M_部門.部門CD,"
		xStr = xStr & " 	M_部門.部門名称,"
		xStr = xStr & " 	ISNULL(M_納品先.納品先CD, ''),"
		xStr = xStr & " 	ISNULL(M_納品先.納品先名称, ''),"
		xStr = xStr & "     ISNULL(CONVERT(VARCHAR,M_納品先.ｾﾝﾀｰﾌｨｰ対象ﾌﾗｸﾞ), '')"
		xStr = xStr & " FROM"
		xStr = xStr & "     M_店舗 WITH(NOLOCK)"
		xStr = xStr & "     INNER JOIN M_部門 WITH(NOLOCK)"
		xStr = xStr & "             ON M_店舗.企業CD = M_部門.企業CD"
		xStr = xStr & "            AND M_店舗.店舗CD = M_部門.店舗CD"
		xStr = xStr & "      LEFT JOIN M_納品先部門関連付け WITH(NOLOCK)"
		xStr = xStr & "             ON M_部門.企業CD = M_納品先部門関連付け.企業CD"
		xStr = xStr & "            AND M_部門.店舗CD = M_納品先部門関連付け.店舗CD"
		xStr = xStr & "            AND M_部門.部門CD = M_納品先部門関連付け.部門CD"
		xStr = xStr & "      LEFT JOIN M_納品先 WITH(NOLOCK)"
		xStr = xStr & "             ON M_納品先部門関連付け.企業CD = M_納品先.企業CD"
		xStr = xStr & "            AND M_納品先部門関連付け.納品先CD = M_納品先.納品先CD"
		'--- WHERE
		xStr = xStr & "	WHERE M_店舗.企業CD = " & xKigyoCd
		xStr = xStr & "	AND ISNULL(M_部門.終了日付,'9999/99/99') > = '" & Format(Now,"yyyy/mm/dd") & "'"
	Else
		xStr = xStr & " SELECT"
		xStr = xStr & " 	M_納品先.企業CD,"
		xStr = xStr & " 	M_納品先.納品先CD,"
		xStr = xStr & " 	M_納品先.納品先名称,"
		xStr = xStr & "     ISNULL(CONVERT(VARCHAR,M_納品先.ｾﾝﾀｰﾌｨｰ対象ﾌﾗｸﾞ), '')"
		xStr = xStr & " FROM"
		xStr = xStr & "     M_納品先 WITH(NOLOCK)"		
		'--- WHERE
		xStr = xStr & "	WHERE M_納品先.企業CD = " & xKigyoCd
	End If
	
	
	'-- 納品先CD
	If xCodeType = "0" And xCodeFrom <> "" then
		'-- 値指定
	    xStr = xStr & "	AND M_納品先.納品先CD = '" & xCodeFrom & "'"
	ElseIf xCodeType = "1" then
		'-- 範囲指定
	    If xCodeFrom <> "" then
			If IsNumeric(xCodeFrom) = True Then
				xStr = xStr & "	AND RIGHT('000000000' + M_納品先.納品先CD, 10) >= RIGHT('000000000' + '" & xCodeFrom & "', 10)"
			Else
				xStr = xStr & "	AND M_納品先.納品先CD >= '" & xCodeFrom & "'"
			End If
	    End if
	    If xCodeTo <> "" then
			If IsNumeric(xCodeTo) = True Then
				xStr = xStr & "	AND RIGHT('000000000' + M_納品先.納品先CD, 10) <= RIGHT('000000000' + '" & xCodeTo & "', 10)"
			Else
				xStr = xStr & "	AND M_納品先.納品先CD <= '" & xCodeTo & "'"
			End If
	    End if
	End if
	
	'--- 納品先名称
	If xNameType = "0" And xName <> "" then
	    xStr = xStr & "	AND M_納品先.納品先名称 LIKE '%" & xName & "%'"
	ElseIf xNameType = "1" And xName <> "" then
	    xStr = xStr & "	AND M_納品先.納品先名称 = '" & xName & "'"
    ElseIf xNameType = "2" And xName <> "" then
	    xStr = xStr & "	AND M_納品先.納品先名称 LIKE '" & xName & "%'"
	ElseIf xNameType = "3" And xName <> "" then
	    xStr = xStr & "	AND M_納品先.納品先名称 LIKE '%" & xName & "'"
	End if
	
	'--- ｾﾝﾀｰﾌｨｰ
	Select Case xCenterFee
	Case "9"
	Case "0","1"
		xStr = xStr & "	AND M_納品先.ｾﾝﾀｰﾌｨｰ対象ﾌﾗｸﾞ=" & xCenterFee
	End Select

	If apSearchMaster_DispType = P_CON_DISP_T_BUMON Or apSearchMaster_DispType = P_CON_DISP_T_NOHIN Then
		'-- 店舗CD
		If xTenpoCd <> "0" Then
			xStr = xStr & "	AND M_店舗.店舗CD = ("
			xStr = xStr & "	SELECT 表示店舗CD FROM MT_店舗選択表示 WHERE ﾛｸﾞｵﾝ企業CD = " & xKigyoCd & " AND 表示順 = " & xTenpoCd & ")"
		ElseIf xBumonCd <> "0" Then
			xStr = xStr & "	AND M_店舗.店舗CD = " & CInt(Left(xBumonCd, 4))
		End If

		'-- 部門CD
		If xBumonCd <> "0" Then
			xStr = xStr & "	AND M_部門.部門CD = " & CInt(Right(xBumonCd, 4))
		End If
	End If

	Select Case apSearchMaster_DispType
	Case P_CON_DISP_T_BUMON
		xStr = xStr & "	ORDER BY M_店舗.店舗CD, M_部門.部門CD, M_納品先.納品先CD"
	Case P_CON_DISP_T_NOHIN
		xStr = xStr & "	ORDER BY M_店舗.店舗CD, M_納品先.納品先CD, M_部門.部門CD"
	Case P_CON_DISP_M_NOHIN
		xStr = xStr & "	ORDER BY M_納品先.納品先CD"
	End Select
	
	asOutputDebugModeSqlLogTxt("afGetSearchMasterSql(search_vbs.asp)"+SESSION("PROCID")+":")
	
	afGetSearchMasterSql = xStr
	
End Function


Sub asSearchMaster_MessageHtml(xstrMessage)
'************************************************************************
'*	関数名			: Sub asSearchMaster_MessageHtml
'*	機能概要		: 検索結果メッセージHTMLを出力
'*	引数			: xstrMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'************************************************************************
%>
<div id="divSearchResult">
	<table width="100%">
	<tr height="80px">
		<td width="100%" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = xstrMessage %></span>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>
