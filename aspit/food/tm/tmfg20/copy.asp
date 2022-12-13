<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.12.13 copy.asp -->

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="copy_js.asp"-->
<!--#INCLUDE FILE="include.asp"-->
<%
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名: copy.asp
'*  機能概要　: 登録画面
'*  備考　　　:
'*  更新履歴　: Rev 11.10.15 新規作成 by 高木
'*          　: Rev 13.10.11 複写元店舗ｺｰﾄﾞを引数に追加 by 土井
'*            : Rev 18.9.26 【保守対応】タイムアウトエラー対応(help-3166) by tamura
'*            : Rev 22.12.13 V2A9-405 レスポンス向上対応 第1フェーズ By 白水
'************************************************************************

'************************************************************************
' ■定数定義 
'************************************************************************
Const P_CON_SUBTITLE   = "複写登録"	'--- タイトル
CONST P_CON_PROGRAM_ID = "TMFG20"	'--- プログラムID

'************************************************************************
' ■変数宣言 
'************************************************************************
Dim apstrSessionID				'SESSIONID
Dim apstrSysDate				'システム日
Dim apstrLogonKigyoCd			'企業CD
Dim apstrPGID					'ﾌﾟﾛｸﾞﾗﾑID
Dim apintFcKbn					'FC区分
Dim apstrSvrUserId              'ﾛｸﾞｲﾝﾕｰｻﾞID
Dim apintTenpoKbn				'店舗区分(1:本部/0:店舗)


Dim apintSetteiFlg			'--- 設定単位（1:FC単位、2:店舗単位）
Dim apstrSelFCOwner			'--- FCｵｰﾅｰ選択
Dim apstrSelTenpo			'--- 店舗選択
Dim apintChkToriatukai      '--- 取扱終了（1:含む）

Dim apstrKigyoCd			'--- 企業CD/FCｵｰﾅｰ企業CD
Dim apstrTargetNm			'--- FCｵｰﾅｰ企業名/店舗名

Dim apMotoKensu_Tbl()		'--- 複写元件数データ

Dim apblnDegugMode			'デバッグモード
'デバッグモード設定
	apblnDegugMode = False
'	apblnDegugMode = True

	'*** 各種ｾﾚｸﾄﾎﾞｯｸｽ使用時必要ﾌﾟﾛｼｰｼﾞｬ ***
	Call csIncludeTenpoSelectHeader()
	Call csIncludeTenpoSecondSearchHeader()
	call csIncludeFCOwnerSelectHeader()
	call csIncludeFCOwnerSearchHeader()

	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	call asMain

Sub asMain()
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  機能概要　: ﾒｲﾝ処理
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 11.10.15 新規作成 by 高木
'************************************************************************
Dim objBASP
Dim xIdx

	'セッションチェック
	If Not(cfSessionCheck_t) Then
		Exit Sub
	End If
	
	'■変数値取得■
	apstrSessionID = Session.SessionID				'SESSIONID
	apstrSysDate    = cfSetDatetime()				'システム日付
	
	'----------------------------------------------
	'　セッション値の取得
	'----------------------------------------------
	apstrLogonKigyoCd	= Trim(CStr(Session("wk_ComCD")))	   '企業CD
	apstrPGID           = Trim(CStr(SESSION("PROCID")))        'ﾌﾟﾛｸﾞﾗﾑID
	apintFcKbn			= CInt(Right(Trim(CStr(SESSION("PROCID"))), 1)) 'FC区分
	apstrSvrUserId		= Session("LogonId")				   'ﾛｸﾞｲﾝﾕｰｻﾞｰID
	apintTenpoKbn       = 0									   '店舗区分【1:本部/0:店舗】
	If Session("wk_ComType") = "3" or Session("wk_ComType") = "5" Then
		'本部
		apintTenpoKbn = 1
	End If
	
	'----------------------------------------------
	'　引継ぎ項目値の取得、初期値設定など
	'----------------------------------------------
	Set objBASP = Server.CreateObject("BASP21")
	apintSetteiFlg	= Request("hidSetteiTaniFlg")
	apstrKigyoCd	= Request("hidKigyoCd")
	apstrTargetNm	= objBASP.Base64(Trim(CStr(Request("hidName"))), 5)
	apstrSelFCOwner			= Request("hidSelFCOwner")
	apstrSelTenpo			= Request("hidSelTenpo")
	If IsNumeric(Request("hidChkToriatukai")) Then
		apintChkToriatukai = Request("hidChkToriatukai")
	Else
		apintChkToriatukai = 0
	End If
	Set objBASP = Nothing
	
	'----------------------------------------------
	'ＤＢ接続
	'----------------------------------------------
	If Not(cfConnectDatabase) Then
		Call asMakeErrorhtml(MSG_ERR001)
		Response.End()
		Exit Sub
	End If
	
	' 操作監視履歴テーブルに処理開始を記録
	If PG_KANSHI = "ON" Then
''		Call cfSrchWriteLog(False, apstrSysDate)
	End If
	
	'■複写元名称・件数データの取得
	If apintSetteiFlg=1 Then
		If Not(afGetMotoKensuFc(apMotoKensu_Tbl)) Then
			Call cfCloseDatabase
			Call asMakeErrorhtml(MSG_ERR001)
			Response.End()
			Exit Sub
		End If
	Else
		If Not(afGetMotoKensuTempo(apMotoKensu_Tbl)) Then
			Call cfCloseDatabase
			Call asMakeErrorhtml(MSG_ERR001)
			Response.End()
			Exit Sub
		End If
	End If
	Call cfCloseDatabase
	
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, "copy.asp：apstrSysDate=" & apstrSysDate, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy.asp：apstrLogonKigyoCd=" & apstrLogonKigyoCd, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy.asp：apintSetteiFlg=" & apintSetteiFlg, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy.asp：hidapstrKitenDay=" & Request("hidapstrKitenDay"), "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy.asp：apstrSelFCOwner=" & apstrSelFCOwner, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy.asp：apstrSelTenpo=" & apstrSelTenpo, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy.asp：apintChkToriatukai=" & apintChkToriatukai, "Debug", apstrPGID)
	End If
	
	Call asMakehtml
	
	'■個別JavaScript関数呼出
	Call asCreateJavascriptForCopy()
	
End Sub

Function afGetCopyMotoItemName(ByRef rValue)
'************************************************************************
'*	関数名			: Function afGetCopyMotoItemName
'*	機能概要		: 複写元項目の名称取得
'*	引数			: ByRef rValue：複写元項目の名称(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.10.25  新規作成 by 吉村
'************************************************************************
	
	afGetCopyMotoItemName = False
	
	'SQL文
	If apintSetteiFlg=1 Then
		'--- FCｵｰﾅｰ
		xStr = "SELECT"
		xStr = xStr & " 企業略称"
		xStr = xStr & " FROM M_企業"
		xStr = xStr & " WHERE CONVERT(NUMERIC,RIGHT('0000000' + CONVERT(VARCHAR,企業CD),8)) = " & CLng(RIGHT(apstrSelFCOwner, 8))
	Else
		'--- 店舗
		xStr = "SELECT"
		xStr = xStr & " 表示名称"
		xStr = xStr & " FROM MT_店舗選択表示"
		xStr = xStr & " WHERE CONVERT( NUMERIC , RIGHT ( '0000000' + CONVERT ( VARCHAR , 表示企業CD ), 8 )) = " & apstrLogonKigyoCd
		xStr = xStr & " AND 表示順 = " & apstrSelTenpo
	End If
	Call asOutputDebugModeSqlLogTxt("afGetCopyMotoItemName(copy.asp)")
	
	Select Case cfGetSearchData(xStr, rValue, False)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetCopyMotoItemName(copy.asp):" & err.Description & "【SQL】" & xStr, "Error", apstrPGID)
		Exit Function
	Case SQL_DATA_NONE
		rValue = ""
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetCopyMotoItemName = True
	
End Function

Function afGetMotoKensuFc(ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetMotoKensuFc
'*	機能概要		: 複写元件数データ取得処理(FC用)
'*	引数			: ByRef rListTbl：複写元件数データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.10.25  新規作成 by 吉村
'*                  : Rev 18.9.26 【保守対応】タイムアウトエラー対応(help-3166) by tamura
'*                  : Rev 22.12.13 V2A9-405 レスポンス向上対応 第1フェーズ By 白水
'************************************************************************
Dim xTempCnt
	
	afGetMotoKensuFc = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " TMP.FCｵｰﾅｰ企業CD"
	xStr = xStr & ",TMP.FCｵｰﾅｰ企業名"
	xStr = xStr & ",ISNULL(現行仕入先登録件数,0) AS 現行仕入先登録件数"
	xStr = xStr & ",ISNULL(現行仕入先大分類登録件数,0) AS 現行仕入先大分類登録件数"
	xStr = xStr & ",ISNULL(現行仕入先食材登録件数,0) AS 現行仕入先食材登録件数"
	xStr = xStr & ",ISNULL(現行大分類登録件数,0) AS 現行大分類登録件数"
	xStr = xStr & ",ISNULL(現行食材登録件数,0) AS 現行食材登録件数"
	xStr = xStr & " FROM"
	xStr = xStr & " (SELECT"
	xStr = xStr & "   " & apstrLogonKigyoCd & " AS 企業CD"
	xStr = xStr & "  ,M_企業.企業CD AS FCｵｰﾅｰ企業CD"
	xStr = xStr & "  ,M_企業.企業略称 AS FCｵｰﾅｰ企業名"
	xStr = xStr & "  FROM M_企業 WITH(NOLOCK)"
	xStr = xStr & "  WHERE M_企業.企業CD = (" & CLng(RIGHT(apstrSelFCOwner, 8)) & ")"
	xStr = xStr & " ) AS TMP"
	xStr = xStr & " LEFT JOIN"
	xStr = xStr & " (SELECT 企業CD,FCｵｰﾅｰ企業CD,COUNT('X') 現行仕入先登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD <> 0"
	xStr = xStr & "    AND 大分類CD = 0"
	xStr = xStr & "    AND 企業食材CD = ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	If apintChkToriatukai <> 1 Then
		xStr = xStr & "    AND NOT EXISTS ("
		xStr = xStr & "     SELECT 'X' FROM M_店舗仕入先選択 WITH(NOLOCK)"
		xStr = xStr & "     LEFT JOIN M_店舗 WITH(NOLOCK)"
		xStr = xStr & "     ON M_店舗.企業CD = M_店舗仕入先選択.企業CD"
		xStr = xStr & "     AND M_店舗.店舗CD = M_店舗仕入先選択.店舗CD"
		xStr = xStr & "     WHERE M_店舗仕入先選択.企業CD = M_店舗仕入単価設定.企業CD"
		xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD = M_店舗仕入単価設定.仕入先CD"
		xStr = xStr & "       AND M_店舗.FCｵｰﾅｰ企業CD = M_店舗仕入単価設定.FCｵｰﾅｰ企業CD"
		xStr = xStr & "       AND M_店舗仕入先選択.取引終了日 < REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/')"
		xStr = xStr & "    )"
	End If
	xStr = xStr & "  GROUP BY 企業CD,FCｵｰﾅｰ企業CD"
	xStr = xStr & " ) AS TMP1 ON TMP1.企業CD = TMP.企業CD AND TMP1.FCｵｰﾅｰ企業CD = TMP.FCｵｰﾅｰ企業CD"
	xStr = xStr & " LEFT JOIN"
	xStr = xStr & " (SELECT 企業CD,FCｵｰﾅｰ企業CD,COUNT('X') 現行仕入先大分類登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD <> 0"
	xStr = xStr & "    AND 大分類CD <> 0"
	xStr = xStr & "    AND 企業食材CD = ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	xStr = xStr & "  GROUP BY 企業CD,FCｵｰﾅｰ企業CD"
	xStr = xStr & " ) AS TMP2 ON TMP2.企業CD = TMP.企業CD AND TMP2.FCｵｰﾅｰ企業CD = TMP.FCｵｰﾅｰ企業CD"
	If apintChkToriatukai <> 1 Then
		xStr = xStr & " LEFT LOOP JOIN"
	Else
		xStr = xStr & " LEFT JOIN"
	End If
	xStr = xStr & " (SELECT 企業CD,FCｵｰﾅｰ企業CD,COUNT('X') 現行仕入先食材登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD <> 0"
	xStr = xStr & "    AND 大分類CD = 0"
	xStr = xStr & "    AND 企業食材CD <> ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	If apintChkToriatukai <> 1 Then
		xStr = xStr & "    AND EXISTS ("
		xStr = xStr & "     SELECT 'X' FROM VM_店舗使用食材一覧 WITH(NOLOCK)"
		xStr = xStr & "     WHERE VM_店舗使用食材一覧.企業CD = M_店舗仕入単価設定.企業CD"
		xStr = xStr & "       AND VM_店舗使用食材一覧.仕入先CD = M_店舗仕入単価設定.仕入先CD"
		xStr = xStr & "       AND VM_店舗使用食材一覧.FCｵｰﾅｰ企業CD = M_店舗仕入単価設定.FCｵｰﾅｰ企業CD"
		'xStr = xStr & "       AND VM_店舗使用食材一覧.大分類CD = M_店舗仕入単価設定.大分類CD"
		xStr = xStr & "       AND VM_店舗使用食材一覧.企業食材CD = M_店舗仕入単価設定.企業食材CD"
		xStr = xStr & "       AND VM_店舗使用食材一覧.取扱開始日 <= REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/')"
		xStr = xStr & "       AND VM_店舗使用食材一覧.取扱終了日 >= REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/')"
		xStr = xStr & "    )"
	End If
	xStr = xStr & "  GROUP BY 企業CD,FCｵｰﾅｰ企業CD"
	xStr = xStr & " ) AS TMP3 ON TMP3.企業CD = TMP.企業CD AND TMP3.FCｵｰﾅｰ企業CD = TMP.FCｵｰﾅｰ企業CD"
	xStr = xStr & " LEFT JOIN"
	xStr = xStr & " (SELECT 企業CD,FCｵｰﾅｰ企業CD,COUNT('X') 現行大分類登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD = 0"
	xStr = xStr & "    AND 大分類CD <> 0"
	xStr = xStr & "    AND 企業食材CD = ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	xStr = xStr & "  GROUP BY 企業CD,FCｵｰﾅｰ企業CD"
	xStr = xStr & " ) AS TMP4 ON TMP4.企業CD = TMP.企業CD AND TMP4.FCｵｰﾅｰ企業CD = TMP.FCｵｰﾅｰ企業CD"
	If apintChkToriatukai <> 1 Then
		xStr = xStr & " LEFT LOOP JOIN"
	Else
		xStr = xStr & " LEFT JOIN"
	End If
	xStr = xStr & " (SELECT 企業CD,FCｵｰﾅｰ企業CD,COUNT('X') 現行食材登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD = 0"
	xStr = xStr & "    AND 大分類CD = 0"
	xStr = xStr & "    AND 企業食材CD <> ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	If apintChkToriatukai <> 1 Then
		xStr = xStr & "    AND EXISTS ("
		xStr = xStr & "     SELECT 'X' FROM VM_店舗使用食材一覧 WITH(NOLOCK)"
		xStr = xStr & "     WHERE VM_店舗使用食材一覧.企業CD = M_店舗仕入単価設定.企業CD"
		'xStr = xStr & "       AND VM_店舗使用食材一覧.仕入先CD = M_店舗仕入単価設定.仕入先CD"
		xStr = xStr & "       AND VM_店舗使用食材一覧.FCｵｰﾅｰ企業CD = M_店舗仕入単価設定.FCｵｰﾅｰ企業CD"
		'xStr = xStr & "       AND VM_店舗使用食材一覧.大分類CD = M_店舗仕入単価設定.大分類CD"
		xStr = xStr & "       AND VM_店舗使用食材一覧.企業食材CD = M_店舗仕入単価設定.企業食材CD"
		xStr = xStr & "       AND VM_店舗使用食材一覧.取扱開始日 <= REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/')"
		xStr = xStr & "       AND VM_店舗使用食材一覧.取扱終了日 >= REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/')"
		xStr = xStr & "    )"
	End If
	xStr = xStr & "  GROUP BY 企業CD,FCｵｰﾅｰ企業CD"
	xStr = xStr & " ) AS TMP5 ON TMP5.企業CD = TMP.企業CD AND TMP5.FCｵｰﾅｰ企業CD = TMP.FCｵｰﾅｰ企業CD"
	Call asOutputDebugModeSqlLogTxt("afGetMotoKensuFc(copy.asp)")
	
	Select Case cfMkArraySearchData(xStr, xTempCnt, rListTbl, False)
	Case SQL_NG, SQL_DATA_NONE
		Call csOutputLogTxt(err.number, "afGetMotoKensuFc(copy.asp):" & err.Description & "【SQL】" & xStr, "Error", apstrPGID)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetMotoKensuFc = True
	
End Function

Function afGetMotoKensuTempo(ByRef rListTbl())
'************************************************************************
'*	関数名			: Function afGetMotoKensuTempo
'*	機能概要		: 複写元件数データ取得処理(店舗用)
'*	引数			: ByRef rListTbl：複写元件数データ(OUT)
'*	戻り値			: True:正常時、False:異常時
'*	備考			:
'*	更新履歴		: Rev 11.10.25  新規作成 by 吉村
'*                  : Rev 18.9.26 【保守対応】タイムアウトエラー対応(help-3166) by tamura
'*                  : Rev 22.12.13 V2A9-405 レスポンス向上対応 第1フェーズ By 白水
'************************************************************************
Dim xTempCnt
	
	afGetMotoKensuTempo = False
	
	'SQL文
	xStr = "SELECT"
	xStr = xStr & " TMP.店舗CD"
	xStr = xStr & ",TMP.店舗名称"
	xStr = xStr & ",ISNULL(現行仕入先登録件数,0) AS 現行仕入先登録件数"
	xStr = xStr & ",ISNULL(現行仕入先大分類登録件数,0) AS 現行仕入先大分類登録件数"
	xStr = xStr & ",ISNULL(現行仕入先食材登録件数,0) AS 現行仕入先食材登録件数"
	xStr = xStr & ",ISNULL(現行大分類登録件数,0) AS 現行大分類登録件数"
	xStr = xStr & ",ISNULL(現行食材登録件数,0) AS 現行食材登録件数"
	xStr = xStr & " FROM"
	xStr = xStr & " (SELECT"
	xStr = xStr & "   " & apstrLogonKigyoCd & " AS 企業CD"
	xStr = xStr & "  ,MT_店舗選択表示.表示店舗CD AS 店舗CD"
	xStr = xStr & "  ,MT_店舗選択表示.表示名称 AS 店舗名称"
	xStr = xStr & "  FROM MT_店舗選択表示 WITH(NOLOCK)"
	xStr = xStr & "  WHERE MT_店舗選択表示.表示企業CD = " & CLng(apstrLogonKigyoCd)
	xStr = xStr & "  AND 表示順 = " & apstrSelTenpo
	xStr = xStr & " ) AS TMP"
	xStr = xStr & " LEFT JOIN"
	xStr = xStr & " (SELECT 企業CD,店舗CD,COUNT('X') 現行仕入先登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD <> 0"
	xStr = xStr & "    AND 大分類CD = 0"
	xStr = xStr & "    AND 企業食材CD = ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	If apintChkToriatukai <> 1 Then
		xStr = xStr & "    AND NOT EXISTS ("
		xStr = xStr & "     SELECT 'X' FROM M_店舗仕入先選択 WITH(NOLOCK)"
		xStr = xStr & "     WHERE M_店舗仕入先選択.企業CD = M_店舗仕入単価設定.企業CD"
		xStr = xStr & "       AND M_店舗仕入先選択.仕入先CD = M_店舗仕入単価設定.仕入先CD"
		xStr = xStr & "       AND M_店舗仕入先選択.店舗CD = M_店舗仕入単価設定.店舗CD"
		xStr = xStr & "       AND M_店舗仕入先選択.取引終了日 < REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/')"
		xStr = xStr & "    )"
	End If
	xStr = xStr & "  GROUP BY 企業CD,店舗CD"
	xStr = xStr & " ) AS TMP1 ON TMP1.企業CD = TMP.企業CD AND TMP1.店舗CD = TMP.店舗CD"
	xStr = xStr & " LEFT JOIN"
	xStr = xStr & " (SELECT 企業CD,店舗CD,COUNT('X') 現行仕入先大分類登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD <> 0"
	xStr = xStr & "    AND 大分類CD <> 0"
	xStr = xStr & "    AND 企業食材CD = ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	xStr = xStr & "  GROUP BY 企業CD,店舗CD"
	xStr = xStr & " ) AS TMP2 ON TMP2.企業CD = TMP.企業CD AND TMP2.店舗CD = TMP.店舗CD"
	If apintChkToriatukai <> 1 Then
		xStr = xStr & " LEFT LOOP JOIN"
	Else
		xStr = xStr & " LEFT JOIN"
	End If
	xStr = xStr & " (SELECT 企業CD,店舗CD,COUNT('X') 現行仕入先食材登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD <> 0"
	xStr = xStr & "    AND 大分類CD = 0"
	xStr = xStr & "    AND 企業食材CD <> ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	If apintChkToriatukai <> 1 Then
		xStr = xStr & "    AND EXISTS ("
		xStr = xStr & "     SELECT 'X' FROM VM_店舗使用食材一覧 WITH(NOLOCK)"
		xStr = xStr & "     WHERE VM_店舗使用食材一覧.企業CD = M_店舗仕入単価設定.企業CD"
		xStr = xStr & "       AND VM_店舗使用食材一覧.仕入先CD = M_店舗仕入単価設定.仕入先CD"
		xStr = xStr & "       AND VM_店舗使用食材一覧.店舗CD = M_店舗仕入単価設定.店舗CD"
		'xStr = xStr & "       AND VM_店舗使用食材一覧.大分類CD = M_店舗仕入単価設定.大分類CD"
		xStr = xStr & "       AND VM_店舗使用食材一覧.企業食材CD = M_店舗仕入単価設定.企業食材CD"
		xStr = xStr & "       AND VM_店舗使用食材一覧.取扱開始日 <= REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/')"
		xStr = xStr & "       AND VM_店舗使用食材一覧.取扱終了日 >= REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/')"
		xStr = xStr & "    )"
	End If
	xStr = xStr & "  GROUP BY 企業CD,店舗CD"
	xStr = xStr & " ) AS TMP3 ON TMP3.企業CD = TMP.企業CD AND TMP3.店舗CD = TMP.店舗CD"
	xStr = xStr & " LEFT JOIN"
	xStr = xStr & " (SELECT 企業CD,店舗CD,COUNT('X') 現行大分類登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD = 0"
	xStr = xStr & "    AND 大分類CD <> 0"
	xStr = xStr & "    AND 企業食材CD = ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	xStr = xStr & "  GROUP BY 企業CD,店舗CD"
	xStr = xStr & " ) AS TMP4 ON TMP4.企業CD = TMP.企業CD AND TMP4.店舗CD = TMP.店舗CD"
	If apintChkToriatukai <> 1 Then
		xStr = xStr & " LEFT LOOP JOIN"
	Else
		xStr = xStr & " LEFT JOIN"
	End If
	xStr = xStr & " (SELECT 企業CD,店舗CD,COUNT('X') 現行食材登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD = 0"
	xStr = xStr & "    AND 大分類CD = 0"
	xStr = xStr & "    AND 企業食材CD <> ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	If apintChkToriatukai <> 1 Then
		xStr = xStr & "    AND EXISTS ("
		xStr = xStr & "     SELECT 'X' FROM VM_店舗使用食材一覧 WITH(NOLOCK)"
		xStr = xStr & "     WHERE VM_店舗使用食材一覧.企業CD = M_店舗仕入単価設定.企業CD"
		'xStr = xStr & "       AND VM_店舗使用食材一覧.仕入先CD = M_店舗仕入単価設定.仕入先CD"
		xStr = xStr & "       AND VM_店舗使用食材一覧.店舗CD = M_店舗仕入単価設定.店舗CD"
		'xStr = xStr & "       AND VM_店舗使用食材一覧.大分類CD = M_店舗仕入単価設定.大分類CD"
		xStr = xStr & "       AND VM_店舗使用食材一覧.企業食材CD = M_店舗仕入単価設定.企業食材CD"
		xStr = xStr & "       AND VM_店舗使用食材一覧.取扱開始日 <= REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/')"
		xStr = xStr & "       AND VM_店舗使用食材一覧.取扱終了日 >= REPLACE(CONVERT(varchar(10),GETDATE(),120),'-','/')"
		xStr = xStr & "    )"
	End If
	xStr = xStr & "  GROUP BY 企業CD,店舗CD"
	xStr = xStr & " ) AS TMP5 ON TMP5.企業CD = TMP.企業CD AND TMP5.店舗CD = TMP.店舗CD"
	Call asOutputDebugModeSqlLogTxt("afGetMotoKensuTempo(copy.asp)")
	
	Select Case cfMkArraySearchData(xStr, xTempCnt, rListTbl, False)
	Case SQL_NG, SQL_DATA_NONE
		Call csOutputLogTxt(err.number, "afGetMotoKensuTempo(copy.asp):" & err.Description & "【SQL】" & xStr, "Error", apstrPGID)
		Exit Function
	Case Else
		'SQL_SUCCESS
	End Select
	
	afGetMotoKensuTempo = True
	
End Function

Sub asMakehtml()
'************************************************************************
'*	関数名			: Sub asMakehtml
'*	機能概要		: Html作成
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.10.25  新規作成 by 吉村
'************************************************************************
Dim xLabel
	If apintSetteiFlg=1 Then
		xLabel = "FCｵｰﾅｰ名"
	Else
		xLabel = "店舗名"
	End If
	
%>
<form name="frmKensaku_Copy">
	<div class="common_search_div_title">
		<div class="common_search_divArrow" style="float:left;">&gt;&gt;</div>
		<div style="float:left;"><%= P_CON_SUBTITLE %></div>
		<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgSubClose" alt="閉じる" class="img_right img_button btnSubClose">
		<img src="<% = G_CON_IMG_BTN_SUB_INSERT %>"	 id="imgRegistration_Copy" alt="登録" class="img_right img_button img_nodisp">
	</div>
	
	<div id="divCopyMotoInfo">
		<table class="tbl_radius tbl_shadow common_search_tbl_margin tablewidth">
		<colgroup>
			<col width="20px">
			<col width="100px">
			<col >
		</colgroup>
		<tr>
			<td class="sub_cell_header" colspan="3">■複写元</td>
		</tr>
		<tr>
			<td class="sub_cell_header" colspan="2"><%= xLabel %></td>
			<td class="sub_cell_field"><% = apMotoKensu_Tbl(1, 0) %></td>
		</tr>
		<tr>
			<td class="sub_cell_header" style="border-bottom:1px #ff3333 solid" colspan="2">現行仕入先登録件数</td>
			<td class="sub_cell_field"><% = cfChgKingaku(apMotoKensu_Tbl(2, 0)) %></td></tr>
		<tr>
			<td class="sub_cell_header" style="border-top:1px #ff3333 solid" rowspan="2"></td>
			<td class="sub_cell_header">　＋　大分類</td>
			<td class="sub_cell_field"><% = cfChgKingaku(apMotoKensu_Tbl(3, 0)) %></td>
		</tr>
		<tr>
			<td class="sub_cell_header">　＋　食材</td>
			<td class="sub_cell_field"><% = cfChgKingaku(apMotoKensu_Tbl(4, 0)) %></td>
		</tr>
		<tr>
			<td class="sub_cell_header" colspan="2">現行大分類登録件数</td>
			<td class="sub_cell_field"><% = cfChgKingaku(apMotoKensu_Tbl(5, 0)) %></td></tr>
		<tr>
			<td class="sub_cell_header" colspan="2">現行食材登録件数</td>
			<td class="sub_cell_field"><% = cfChgKingaku(apMotoKensu_Tbl(6, 0)) %></td>
		</tr>
		</table>
	</div>
	
	<div id="divKensakuJoukenRetry" style="display:none">
		<table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth">
		<colgroup>
			<col width="130px">
			<col >
		</colgroup>
		<tr>
			<td class="sub_cell_header" colspan="2">
				<table width="100%">
				<tr>
					<td class="common_search_cell_title" style="padding-left:120px;">
						検 索 条 件
					</td>
					<td>
						<img src="<% = G_CON_IMG_BTN_SUB_SEARCH_AGAIN %>" id="imgSearchAgain_Copy" alt="再検索" class="img_right img_button" />
					</td>
				</tr>
				</table>
			</td>
		</tr>
		</table>
	</div>
	<div id="divKensakuJouken">
		<table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth">
		<colgroup>
			<col width="130px">
			<col >
		</colgroup>
		<tr>
			<td class="sub_cell_header" colspan="2">
				<table width="100%">
				<tr>
					<td class="common_search_cell_title" style="padding-left:120px;">
						検 索 条 件
					</td>
					<td>
						<img src="<% = G_CON_IMG_BTN_SUB_SEARCH %>" id="imgSearch_Copy" alt="検索" class="img_right img_button" />
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td class="sub_cell_header">表示件数</td>
			<td class="sub_cell_field">
				<select class="selNum2" id="selDisplayCount_Copy">
					<option value="5">5</option>
					<option value="10" selected>10</option>
					<option value="15">15</option>
					<option value="20">20</option>
					<option value="25">25</option>
				</select>件
			</td>
		</tr>
		<tr>
			<td class="sub_cell_header">複写設定単位</td>
			<td class="sub_cell_field">
				<input type="radio" name="rdoSetteiTani_Copy" id="rdoSetteiTani_Copy_1" value="1" onclick="asTaniChange_Copy(1)" checked>
				<label for="rdoSetteiTani_Copy_1">FC</label>
				<input type="radio" name="rdoSetteiTani_Copy" id="rdoSetteiTani_Copy_2" value="2" onclick="asTaniChange_Copy(2)">
				<label for="rdoSetteiTani_Copy_2">店舗</label>
			</td>
		</tr>
		<!-- FCｵｰﾅｰ名 -->
		<tr id="areaFC_copy" style="display:none">
			<!--
			<td class="sub_cell_header FCOwnerSecondSearchAreaOpener" style="height:100px">FCｵｰﾅｰ名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px">
			-->
			<td class="sub_cell_header" style="height:100px">FCｵｰﾅｰ名
			</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_FCOwner_InitValue"	name="Select_FCOwner_InitValue"	   value="<%= apstrSelFCOwner %>">
				<input type="hidden" id="idSelect_FCOwner_FlagNoSelect" name="Select_FCOwner_FlagNoSelect" value="1">
				<select id="idFCOwnerSelector_Copy" name="selFCOwnerList" class="sel_100per" multiple size="7" ></select>
			</td>
		</tr>
		<!-- 店舗名 -->
		<tr id="areaTenpo_copy" style="display:none">
			<!--
			<td class="sub_cell_header TenpoSecondSearchAreaOpener" style="height:100px">店舗名
				<img src="<%=G_CON_IMG_ICON_SEARCH_GLASS%>" id="imgTenpoSearch" class="img_button" width="20px" height="20px">
			-->
			<td class="sub_cell_header" style="height:100px">店舗名
			</td>
			<td class="cell_field">
				<input type="hidden" id="idSelect_Tenpo_InitValue" name="Select_Tenpo_InitValue" value="<%= apstrSelTenpo %>">
				<input type="hidden" id="idSelect_Tenpo_FlagNoSelect" name="Select_Tenpo_FlagNoSelect" value="1">
				<select id="idTenpoSelector_Copy" name="selTenpoList" class="sel_100per" multiple size="7"></select>
			</td>
		</tr>
		<tr>
			<td class="sub_cell_header">価格設定</td>
			<td class="sub_cell_field">
				<input type="radio" name="rdoKakakuSettei_Copy" id="rdoKakakuSettei_1" value="1" checked>
				<label for="rdoKakakuSettei_1">全て</label>
				<input type="radio" name="rdoKakakuSettei_Copy" id="rdoKakakuSettei_2" value="2">
				<label for="rdoKakakuSettei_2">未設定</label>
				<input type="radio" name="rdoKakakuSettei_Copy" id="rdoKakakuSettei_3" value="3">
				<label for="rdoKakakuSettei_3">設定済</label>
			</td>
		</tr>
		</table>
	</div>
	<div id="divKensakuReset" style="margin-top: 10px;margin-bottom: 0px">
		<!-- ﾘｾｯﾄﾎﾞﾀﾝ -->
		<table width="510px">
		<tr>
			<td>
				<img src="<% = G_CON_IMG_BTN_SUB_RESET %>" id="imgSubClear" alt="入力リセット" class="img_right img_button"
				 onclick="frmKensaku_Copy.reset();asIntialize();">
			</td>
		</tr>
		</table>
	</div>
	
	<div id="divKensakuKekka" style="display:none">
	</div>
	
	<div id="divCopyMessage" style="display:none">
	</div>
	
	<input type="hidden" id="hidMotoSetteiTani"	value="<% = apintSetteiFlg %>">
	<input type="hidden" id="hidMotoFCOwner"	value="<% = apstrSelFCOwner %>">
	<input type="hidden" id="hidMotoTenpo"		value="<% = apstrSelTenpo %>">
	<!-- Rev 13.10.11 add 表示順が渡っていたので店舗ｺｰﾄﾞも渡す -->
	<input type="hidden" id="hidMotoTenpoCode"	value="<% = apMotoKensu_Tbl(0, 0) %>">
	<input type="hidden" id="hidCopyTarget">
</form>
<%
End Sub

Sub asMakeErrorhtml(vMessage)
'************************************************************************
'*	関数名			: Sub asMakeErrorhtml
'*	機能概要		: エラーHtml作成
'*	引数			: vMessage：メッセージ
'*	備考			:
'*	更新履歴		: Rev 11.10.25  新規作成 by 吉村
'************************************************************************
%>
	<table width="90%" height="200px">
	<tr>
		<td width="90%" height="200px" align="center" valign="middle">
			<span class="forMessage"><% = vMessage %></span>
		</td>
	</tr>
	</table>
<%
End Sub

Sub asOutputDebugModeSqlLogTxt(vPlaceName)
'************************************************************************
'*	関数名			: Sub asOutputDebugModeSqlLogTxt
'*	機能概要		: SQL文字列出力用デバッグログ
'*	引数			: vPlaceName："関数名(aspファイル名)"
'*	備考			:
'*	更新履歴		: Rev 11.10.25  新規作成 by 吉村
'************************************************************************
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, vPlaceName & ":【SQL】" & xStr, "Debug", apstrPGID)
	End If
End Sub
%>
