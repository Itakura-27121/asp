<%@ Language=VBScript %>
<% Option Explicit %>

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../tafa40/const.asp"-->
<!--#INCLUDE FILE="../tafa40/uploadhistory_ajax_js.asp"-->
<!--#INCLUDE FILE="../tafa40/uploadhistory_ajax_html.asp"-->
<%

'************************************************************************
'*  ファイル名	: meisai_ajax_search.asp
'*  機能概要	: 検索処理時のajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
	Dim aplngKigyoCd
	Dim apintPhase
	Dim apintSyoriMode
	Dim apStrSyoriTime	'実行日時
	Dim apIntSyoriId	'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_ﾚｼﾋﾟ 処理ID
	Dim apintErrorCd	'-- ｴﾗｰｺｰﾄﾞ
	
	Dim xListCnt
	Dim xListTbl()

	Dim agstrLastFileNm
	
	Dim objBASP
	
	
	'■ 定数宣言
	'-- L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間
	Const P_CON_SYORIID			 = 0	'-- 処理ID
	Const P_CON_JIKONITIJI		 = 1	'-- 実行日時
	Const P_CON_USERID			 = 2	'-- ﾕｰｻﾞID
	Const P_CON_NENGETU			 = 3	'-- 年月
	Const P_CON_SYORISTATUS		 = 4	'-- 処理ｽﾃｰﾀｽ
	Const P_CON_SEND_FILE_NAME	 = 5	'-- 送信ﾌｧｲﾙ名
	Const P_CON_BACKUP_FILE_PATH = 6	'-- ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙﾊﾟｽ
	Const P_CON_ERR_FILE_PATH	 = 7	'-- ｴﾗｰﾌｧｲﾙﾊﾟｽ
	
	
	Call asMain


Sub asMain()
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	

	'--------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"


	'--------------------------------------------------
	'	POSTされた値を取得
	'--------------------------------------------------
	Call asRequestDataSet()
		
	'--------------------------------------------------
	' Javascript読み込み
	'--------------------------------------------------
	Call asCreateJavascriptHtml_MeisaiUploadHistory()
	
	
	If apintErrorCd <> 0 Then
		Call asCreateHtml_MeisaiUploadHistory_Message(apintErrorCd)
		Exit Sub
	End If
		
	Select Case apintPhase
		
	Case "1"	'-- ◆アップロード履歴画面表示

		'-- L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間 取得
		if Not (afGetUploadF()) then
			Call asCreateHtml_MeisaiUploadHistory_Message(apintErrorCd)
			Exit Sub
		end if

		'ｱｯﾌﾟﾛｰﾄﾞ履歴画面表示
		Call asCreateHtml_MeisaiUploadHistory()

	case else

	end select
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase

End Sub


Sub asRequestDataSet
'************************************************************************
'*	関数名　　	: Sub asRequestDataSet
'*	機能概要	: リクエスト値のセット
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
	
	apintPhase		= CInt(Trim(CStr(Request("hidPhase"))))		'-- フェーズフラグ取得
	apIntSyoriId	= cfRequestToCLng("intSyoriId", 0)
	aplngKigyoCd	= Session("wk_ComCD")
	if request("strSyoriTime") <> "" then
		apStrSyoriTime   = cfRequestToCStr("strSyoriTime")
	else
		apStrSyoriTime = cfSetDatetime()
	end if
	if request("hidULErrCd") <> "" then							'-- エラーコード取得
		apintErrorCd = CInt(Trim(CStr(Request("hidULErrCd"))))
	else
		apintErrorCd	= 0
	end if

End Sub


Function afGetUploadF()
'************************************************************************
'*	関数名　　	: Sub afGetUploadF()
'*  機能概要　	: L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間より処理ｽﾃｰﾀｽを取得
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'************************************************************************
Dim xSql
Dim xParameterList
Dim xPageHoukou
Dim xMax
Dim xRcdNumber
Dim xLimitDayTime

	afGetUploadF = false
	
	on error resume next
	
	Set xParameterList = New ParameterList
	
	'SQL文	
	xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "     TOP 100 "
	xSql = xSql & "     L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間.処理ID "
	xSql = xSql & "     ,L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間.実行日時 "
	xSql = xSql & "     ,L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間.ﾕｰｻﾞID "
	xSql = xSql & "     ,L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間.年月 "
	xSql = xSql & "     ,L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間.処理ｽﾃｰﾀｽ "
	xSql = xSql & "     ,L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間.送信ﾌｧｲﾙ名 "
	xSql = xSql & "     ,L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間.ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙﾊﾟｽ "
	xSql = xSql & "     ,L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間.ｴﾗｰﾌｧｲﾙﾊﾟｽ "
	xSql = xSql & " FROM "
	xSql = xSql & "     L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間 "
	xSql = xSql & " WHERE "
	xSql = xSql & "         L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間.企業CD = ?"
	xSql = xSql & " ORDER BY "
	xSql = xSql & "			L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_労働時間.実行日時 DESC "

	Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)			'Numeric(8, 0)

	select case cfMkArraySearchData_Param(xSql,xParameterList, xListCnt, xListTbl,"afInsRecipeULLog(upload_iframe.asp):Action3", SESSION("PROCID"), apblnConst_DebugMode)
	case SQL_NG
		apintErrorCd = SQL_NG
		Exit function
	case SQL_DATA_NONE,SQL_DATA_DEL
		apintErrorCd = SQL_DATA_NONE
		Exit function
	case SQL_SUCCESS
	end select
	afGetUploadF=true
End Function

%>
