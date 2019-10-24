<%@ Language=VBScript %>
<% Option Explicit %>

<!-- configSearchPattern.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../tbf000/configSearch_pattern/configSearchList_html.asp"-->
<%
'************************************************************************
'*  ファイル名	: configSearchPattern.asp
'*  機能概要	: 勤怠ポータル
'*  備考		: 
'*  更新履歴	: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************

Dim apintPortal_FcMode			'-- FC処理モード(0:通常 1:ｼﾞｰ 2:ｻﾞｰ 3:SVR)
Dim apstrPortal_SessionID		'-- ｾｯｼｮﾝID
Dim apstrPortal_UserID			'-- ﾕｰｻﾞID
Dim apstrPortal_LogonKigyoCD	'-- ﾛｸﾞｵﾝ企業CD
Dim apstrMeisai_KitenDay		'-- 基点日
Dim apintPortal_SearchMode		'-- 検索モード(3:セキュリティ設定、5:警告条件設定）

'■リスト表示用
Dim apSearchPattern_Houkou		'検索方向
Dim apSearchPattern_DispMaxCnt	'表示件数
Dim apSearchPattern_RcdNumber	'レコードナンバー
Dim apSearchPattern_PatternCnt	'件数
Dim apSearchPattern_PatternTbl()'検索結果データ

Dim apSearchPattern_Result
	

	call afMain
	
%>
<%
Sub afMain()
'************************************************************************
'*  関数名		: Function afMain() 
'*  機能概要	: セキュリティ設定画面の検索レイヤー（検索条件）HTMLを生成する
'*	引数		: vSearchType	：検索タイプ
'*  備考		: 
'*  更新履歴	: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
	
	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit sub
	End If

	apintPortal_FcMode			= CInt(Right(Session("PROCID"),1))
	apstrPortal_SessionID		= SESSION("PROCID")
	apstrPortal_UserID			= Trim(CStr(Session("LogonId")))
	apstrPortal_LogonKigyoCD	= Trim(CStr(Session("wk_ComCd")))
	apstrMeisai_KitenDay		= Trim(CStr(Request("hidKitenDay")))
	apintPortal_SearchMode		= Trim(CStr(Request("SearchType")))

	call afSearchPattern_GetPatternList()

end Sub	
%>

<%
Function afSearchPattern_GetPatternList()
'************************************************************************
'*	関数名			: Function afSearchPattern_GetPatternList
'*	機能概要		: パターンのリストを取得
'*	引数			: なし
'*  戻り値			: SQL_DATA_NONE : 検索結果なし
'*					: SQL_DATA_DEL  : 他ユーザによる削除
'*					: SQL_NG        : SQLエラー
'*					: その他        : 取得成功
'*	備考			:
'*  更新履歴		: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xKigyoCd
Dim xCodeFrom
Dim xCodeTo
Dim xCodeType
Dim xName
Dim xNameType
Dim xStartDay
Dim objBASP
Dim xResult
Dim xStr
	
	Set objBASP = Server.CreateObject("BASP21")
	
	'POSTされた値を取得
	xKigyoCd				= CLng(Trim(CStr(Request("KigyoCd"))))
	xCodeFrom				= Trim(CStr(Request("CodeFrom")))
	xCodeTo					= Trim(CStr(Request("CodeTo")))
	xCodeType				= CInt(Trim(CStr(Request("CodeType"))))
	xName					= objBASP.Base64(Trim(CStr(Request("Name"))), 5)
	xNameType				= CInt(Trim(CStr(Request("NameType"))))
	
	apSearchPattern_DispMaxCnt	= CInt(Trim(CStr(Request("DispMaxCnt"))))
	apSearchPattern_Houkou		= CInt(Trim(CStr(Request("Houkou"))))
	apSearchPattern_RcdNumber		= CLng(Trim(CStr(Request("RcdNumber"))))
	
	Set objBASP = Nothing
	
	xStr = afGetSql_Security(xKigyoCd, xCodeFrom, xCodeTo, xCodeType, xName, xNameType)
	
	'SQL実行
	apSearchPattern_Result = cfMkSearchTbl(xStr, _
							apSearchPattern_Houkou, _
							apSearchPattern_DispMaxCnt, _
							apSearchPattern_RcdNumber, _
							apSearchPattern_PatternCnt, _
							apSearchPattern_PatternTbl, _
							True)
		
	Select Case apSearchPattern_Result
	Case SQL_DATA_NONE
		Call asSearchPattern_MessageHtml("検索データはありませんでした")
	Case SQL_DATA_DEL
		Call asSearchPattern_MessageHtml("ユーザによりデータが削除されています<br>検索をやり直してください")
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afSearchPattern_GetPatternList(configSearchPattern.asp):" & err.Description & "【SQL】" & xStr, "Error", apstrPortal_SessionID)
		Call asSearchPattern_MessageHtml("処理がタイムアウトになりました。<br>時間をおいて再度実行してください")
	Case Else
		Call asConfigSearchListPatternHtml()
	End Select
		
End Function
%>

<%
Function afGetSql_Security(xKigyoCd, xCodeFrom, xCodeTo, xCodeType, xName, xNameType)
'************************************************************************
'*	関数名			: Function afGetSql_Security
'*	版数			: 001
'*	機能概要		: M_勤怠基本ｶｳﾝﾄ単価設定を検索するSQLの作成
'*	引数			: なし
'*  戻り値			: SQL文字列
'*	備考			:
'*  更新履歴		: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xSql
Dim xTempCnt
Dim xTempTbl()

	xSql =		"SELECT "
	xSql = xSql & "   企業CD "
	xSql = xSql & ", 変形詳細ﾊﾟﾀｰﾝCD "
	xSql = xSql & ", 変形詳細ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & " FROM"
	xSql = xSql & "  M_企業変形詳細ﾊﾟﾀｰﾝ "
	xSql = xSql & " WHERE "
	xSql = xSql & "  企業CD = " & xKigyoCd
	xSql = xSql & " AND 変形詳細ﾊﾟﾀｰﾝCD <> 0 "
	'ﾊﾟﾀｰﾝCD条件
	If xCodeType = 0 And xCodeFrom <> "" Then
		xSql = xSql &		"    AND 変形詳細ﾊﾟﾀｰﾝCD = " & xCodeFrom
	End If
	If xCodeType = 1 And xCodeFrom <> "" Then
		xSql = xSql &		"    AND 変形詳細ﾊﾟﾀｰﾝCD >= " & xCodeFrom
	End If
	If xCodeType = 1 And xCodeTo <> "" Then
		xSql = xSql &		"    AND 変形詳細ﾊﾟﾀｰﾝCD <= " & xCodeTo
	End If
	'ﾊﾟﾀｰﾝ名称条件
	If xNameType = 0 And xName <> "" Then
		xSql = xSql &		"    AND 変形詳細ﾊﾟﾀｰﾝ名称 LIKE '%" & xName & "%'"
	End If
	If xNameType = 1 And xName <> "" Then
		xSql = xSql &		"    AND 変形詳細ﾊﾟﾀｰﾝ名称 = '" & xName & "'"
	End If
	If xNameType = 2 And xName <> "" Then
		xSql = xSql &		"    AND 変形詳細ﾊﾟﾀｰﾝ名称 LIKE '" & xName & "%'"
	End If
	If xNameType = 3 And xName <> "" Then
		xSql = xSql &		"    AND 変形詳細ﾊﾟﾀｰﾝ名称 LIKE '%" & xName & "'"
	End If
	xSql = xSql & " UNION ALL "
	xSql = xSql & "SELECT "
	xSql = xSql & "  企業CD "
	xSql = xSql & ", 変形詳細ﾊﾟﾀｰﾝCD "
	xSql = xSql & ", 変形詳細ﾊﾟﾀｰﾝ名称 "
	xSql = xSql & " FROM"
	xSql = xSql & "   M_企業変形詳細ﾊﾟﾀｰﾝ "
	xSql = xSql & " WHERE "
	xSql = xSql & "  企業CD = " & xKigyoCd
	xSql = xSql & " AND 変形詳細ﾊﾟﾀｰﾝCD = 0 "
	
	xSql = xSql & " ORDER BY 変形詳細ﾊﾟﾀｰﾝCD "
	
	afGetSql_Security = xSql

End Function
%>

<%
Function afGetGetsudoStartDate(vKigyoCd)
'************************************************************************
'*	関数名			: Function afGetGetsudoStartDate
'*	版数			: 001
'*	機能概要		: 月度開始日を取得
'*	引数			: vKigyoCd：企業CD
'*  戻り値			: 月度開始日または今日の日付
'*	備考			:
'*  更新履歴		: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
Dim xTempCnt
Dim xTempTbl()
Dim xMonth
Dim xStartDay
Dim xEndDay
	
	afGetGetsudoStartDate = Format(Now, "yyyy/mm/dd")
	
	'SQL文
	xStr = "SELECT 決算日,月度ﾌﾗｸﾞ"
	xStr = xStr & " FROM M_企業"
	xStr = xStr & " WHERE 企業CD = " & vKigyoCd
	
	Select Case cfMkArraySearchData(xStr, xTempCnt, xTempTbl, false)
	Case SQL_NG,SQL_DATA_NONE
		Call csOutputLogTxt(err.number, "afGetGetsudoStartDate(configSearchPattern.asp):" & err.Description & "【SQL】" & xStr, "Error", apstrPortal_SessionID)
		Call asSearchPattern_MessageHtml("処理がタイムアウトになりました。<br>時間をおいて再度実行してください")
		Exit Function
	Case Else
		'SQL_SUCCESS
		Call csGetGetudo(cfSetDatetime, xTempTbl(0,0), xTempTbl(1,0), xMonth)
		Call csGetGetudoDate(xMonth, xTempTbl(0,0), xTempTbl(1,0), xStartDay, xEndDay)
		
		afGetGetsudoStartDate = xStartDay
	End Select
	
End Function
%>

<%
Sub asSearchPattern_MessageHtml(xstrMessage)
'************************************************************************
'*	関数名		: Sub asSearchPattern_MessageHtml
'*	機能概要	: 検索結果メッセージHTMLを出力
'*	引数		: xstrMessage：メッセージ
'*	備考		:
'*  更新履歴	: Rev 14.10.27 勤怠シフト４次対応　by 安田
'************************************************************************
%>
<div id="divSearchResult">
	<table width="100%">
	<tr height="200px">
		<td width="100%" align="center" valign="middle">
			<span style="color: red; font-weight: bold;"><% = xstrMessage %></span>
		</td>
	</tr>
	</table>
</div>
<%
End Sub
%>

