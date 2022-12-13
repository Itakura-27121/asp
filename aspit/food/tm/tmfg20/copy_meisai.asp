<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.12.13 copy_meisai.asp -->

<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<%
Response.Buffer = TRUE
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名: copy_meisai.asp
'*  機能概要　: 複写登録の明細画面
'*  備考　　　:
'*  更新履歴　: Rev 11.10.15 新規作成 by 吉村
'*          　: Rev 18.9.26 【保守対応】タイムアウトエラー対応(help-3166) by tamura
'*            : Rev 21.6.14  No.255 【保守対応】【相談】店舗価格マスタを複写しようとすると非同期通信エラーが出たり表示に時間がかかる（help-6782） by 鈴木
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

Dim apSearchCopyDest_DispMaxCnt			'表示件数
Dim apSearchCopyDest_SetteiTani			'複写設定単位
Dim apSearchCopyDest_FCOwnerSelector	'FCｵｰﾅｰ名
Dim apSearchCopyDest_TenpoSelector		'店舗名
Dim apSearchCopyDest_KakakuSettei		'価格設定
Dim apSearchCopyDest_ChkToriatukai		'取扱終了（1:含む）
Dim apSearchCopyDest_Houkou				'検索方向
Dim apSearchCopyDest_RcdNumber			'レコードナンバー
Dim apSearchCopyDest_Cnt		'件数
Dim apSearchCopyDest_Tbl()		'検索結果データ
Dim apSearchCopyDest_Result		'検索結果

Dim apblnDegugMode			'デバッグモード
'デバッグモード設定
	apblnDegugMode = False
'	apblnDegugMode = True

	'----------------------------------------------
	'　ﾒｲﾝ処理
	'----------------------------------------------
	call asMain

Sub asMain()
'************************************************************************
'*	関数名			: Sub asMain
'*	機能概要		: ﾒｲﾝ処理
'*	引数			: 無し
'*	備考			:
'*	更新履歴		: Rev 11.10.25  新規作成 by 吉村
'************************************************************************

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
	
	'----------------------------------------------
	'　引継ぎ項目値の取得、初期値設定など
	'----------------------------------------------
	apSearchCopyDest_DispMaxCnt			= CInt(Trim(CStr(Request("DisplayCount"))))
	apSearchCopyDest_SetteiTani			= CInt(Trim(CStr(Request("SetteiTani"))))
	apSearchCopyDest_FCOwnerSelector	= Trim(CStr(Request("FCOwnerSelector")))
	apSearchCopyDest_TenpoSelector		= Trim(CStr(Request("TenpoSelector")))
	apSearchCopyDest_KakakuSettei		= CInt(Trim(CStr(Request("KakakuSettei"))))
	apSearchCopyDest_ChkToriatukai		= CInt(Trim(CStr(Request("ChkToriatukai"))))
	apSearchCopyDest_Houkou				= CInt(Trim(CStr(Request("Houkou"))))
	apSearchCopyDest_RcdNumber			= CLng(Trim(CStr(Request("RcdNumber"))))
	If apblnDegugMode Then
		Call csOutputLogTxt(err.number, "copy_meisai.asp：apSearchCopyDest_DispMaxCnt=" & apSearchCopyDest_DispMaxCnt, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy_meisai.asp：apSearchCopyDest_SetteiTani=" & apSearchCopyDest_SetteiTani, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy_meisai.asp：apSearchCopyDest_FCOwnerSelector=" & apSearchCopyDest_FCOwnerSelector, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy_meisai.asp：apSearchCopyDest_TenpoSelector=" & apSearchCopyDest_TenpoSelector, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy_meisai.asp：apSearchCopyDest_KakakuSettei=" & apSearchCopyDest_KakakuSettei, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy_meisai.asp：apSearchCopyDest_ChkToriatukai=" & apSearchCopyDest_ChkToriatukai, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy_meisai.asp：apSearchCopyDest_Houkou=" & apSearchCopyDest_Houkou, "Debug", apstrPGID)
		Call csOutputLogTxt(err.number, "copy_meisai.asp：apSearchCopyDest_RcdNumber=" & apSearchCopyDest_RcdNumber, "Debug", apstrPGID)
	End If
	
	'■複写先件数データの取得
	If apSearchCopyDest_SetteiTani=1 Then
		If apSearchCopyDest_FCOwnerSelector = "" Then
			Call asMakeErrorhtml(MSG_INF007)
			Exit Sub
		End If
		xStr = afGetSakiKensuFcSql()
	Else
		If apSearchCopyDest_TenpoSelector = "" Then
			Call asMakeErrorhtml(MSG_INF007)
			Exit Sub
		End If
		xStr = afGetSakiKensuTempoSql()
	End If
	Call asOutputDebugModeSqlLogTxt("afGetSakiKensu(copy_meisai.asp)")
	'SQL実行
	apSearchCopyDest_Result = cfMkSearchTbl(xStr, _
											apSearchCopyDest_Houkou, _
											apSearchCopyDest_DispMaxCnt, _
											apSearchCopyDest_RcdNumber, _
											apSearchCopyDest_Cnt, _
											apSearchCopyDest_Tbl, _
											True)
	
	Select Case apSearchCopyDest_Result
	Case SQL_DATA_NONE
		Call asMakeErrorhtml(MSG_INF007)
	Case SQL_DATA_DEL
		Call asMakeErrorhtml(MSG_ERR002)
	Case SQL_NG
		Call csOutputLogTxt(err.number, "afGetSakiKensu(copy_meisai.asp):" & err.Description & "【SQL】" & xStr, "Error", apstrPGID)
		Call asMakeErrorhtml(MSG_ERR001)
	Case Else
		Call asMakehtml
	End Select
	
	
End Sub

Function afGetSakiKensuFcSql()
'************************************************************************
'*	関数名			: Function afGetSakiKensuFcSql
'*	機能概要		: 複写先件数データ取得SQLの処理(FC用)
'*	引数			: なし
'*	戻り値			: SQL文字列
'*	備考			:
'*	更新履歴		: Rev 11.10.25  新規作成 by 吉村
'*                  : Rev 18.9.26 【保守対応】タイムアウトエラー対応(help-3166) by tamura
'*                  : Rev 21.6.14  No.255 【保守対応】【相談】店舗価格マスタを複写しようとすると非同期通信エラーが出たり表示に時間がかかる（help-6782） by 鈴木
'*                  : Rev 22.12.13 V2A9-405 レスポンス向上対応 第1フェーズ By 白水
'************************************************************************
Dim xFcList
Dim xFcListStr
Dim xIdx
	xFcList = Split(apSearchCopyDest_FCOwnerSelector, ",")
	For xIdx = 0 To UBound(xFcList)
		If xIdx = 0 Then
			xFcListStr = CStr(CLng(RIGHT(xFcList(xIdx), 8)))
		Else
			xFcListStr = xFcListStr & "," & CStr(CLng(RIGHT(xFcList(xIdx), 8)))
		End If
	Next
	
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
	xStr = xStr & "  WHERE M_企業.企業CD IN (" & xFcListStr & ")"
	xStr = xStr & " ) AS TMP"
	xStr = xStr & " LEFT JOIN"
	xStr = xStr & " (SELECT 企業CD,FCｵｰﾅｰ企業CD,COUNT('X') 現行仕入先登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD <> 0"
	xStr = xStr & "    AND 大分類CD = 0"
	xStr = xStr & "    AND 企業食材CD = ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	If apSearchCopyDest_ChkToriatukai <> 1 Then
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
	If apSearchCopyDest_ChkToriatukai <> 1 Then
		xStr = xStr & " LEFT LOOP JOIN"
	Else
		xStr = xStr & " LEFT JOIN"
	End If
	xStr = xStr & " (SELECT 企業CD,FCｵｰﾅｰ企業CD,COUNT('X') 現行仕入先食材登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD <> 0"
	xStr = xStr & "    AND 大分類CD = 0"
	xStr = xStr & "    AND 企業食材CD <> ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	If apSearchCopyDest_ChkToriatukai <> 1 Then
		xStr = xStr & "    AND EXISTS ("
		xStr = xStr & "     SELECT 'X' FROM VM_店舗使用食材一覧_2018 AS VM_店舗使用食材一覧 WITH(NOLOCK)"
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
	If apSearchCopyDest_ChkToriatukai <> 1 Then
		xStr = xStr & " LEFT LOOP JOIN"
	Else
		xStr = xStr & " LEFT JOIN"
	End If
	xStr = xStr & " (SELECT 企業CD,FCｵｰﾅｰ企業CD,COUNT('X') 現行食材登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD = 0"
	xStr = xStr & "    AND 大分類CD = 0"
	xStr = xStr & "    AND 企業食材CD <> ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	If apSearchCopyDest_ChkToriatukai <> 1 Then
		xStr = xStr & "    AND EXISTS ("
		xStr = xStr & "     SELECT 'X' FROM VM_店舗使用食材一覧_2018 AS VM_店舗使用食材一覧 WITH(NOLOCK)"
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
	Select Case apSearchCopyDest_KakakuSettei
	Case 2	'未設定
		xStr = xStr & " WHERE ISNULL(現行仕入先登録件数,0) = 0"
		xStr = xStr & " AND ISNULL(現行仕入先大分類登録件数,0) = 0"
		xStr = xStr & " AND ISNULL(現行仕入先食材登録件数,0) = 0"
		xStr = xStr & " AND ISNULL(現行大分類登録件数,0) = 0"
		xStr = xStr & " AND ISNULL(現行食材登録件数,0) = 0"
	Case 3	'設定済
		xStr = xStr & " WHERE ISNULL(現行仕入先登録件数,0) > 0"
		xStr = xStr & " OR ISNULL(現行仕入先大分類登録件数,0) > 0"
		xStr = xStr & " OR ISNULL(現行仕入先食材登録件数,0) > 0"
		xStr = xStr & " OR ISNULL(現行大分類登録件数,0) > 0"
		xStr = xStr & " OR ISNULL(現行食材登録件数,0) > 0"
	End Select
	
	afGetSakiKensuFcSql = xStr
	
End Function

Function afGetSakiKensuTempoSql()
'************************************************************************
'*	関数名			: Function afGetSakiKensuTempoSql
'*	機能概要		: 複写先件数データ取得SQLの処理(店舗用)
'*	引数			: なし
'*	戻り値			: SQL文字列
'*	備考			:
'*	更新履歴		: Rev 11.10.25  新規作成 by 吉村
'*                  : Rev 18.9.26 【保守対応】タイムアウトエラー対応(help-3166) by tamura
'*                  : Rev 21.6.14  No.255 【保守対応】【相談】店舗価格マスタを複写しようとすると非同期通信エラーが出たり表示に時間がかかる（help-6782） by 鈴木
'*                  : Rev 22.12.13 V2A9-405 レスポンス向上対応 第1フェーズ By 白水
'************************************************************************
	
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
	xStr = xStr & "  AND 表示順 IN (" & apSearchCopyDest_TenpoSelector & ")"
	xStr = xStr & " ) AS TMP"
	xStr = xStr & " LEFT JOIN"
	xStr = xStr & " (SELECT 企業CD,店舗CD,COUNT('X') 現行仕入先登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD <> 0"
	xStr = xStr & "    AND 大分類CD = 0"
	xStr = xStr & "    AND 企業食材CD = ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	If apSearchCopyDest_ChkToriatukai <> 1 Then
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
	If apSearchCopyDest_ChkToriatukai <> 1 Then
		xStr = xStr & " LEFT LOOP JOIN"
	Else
		xStr = xStr & " LEFT JOIN"
	End If
	xStr = xStr & " (SELECT 企業CD,店舗CD,COUNT('X') 現行仕入先食材登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD <> 0"
	xStr = xStr & "    AND 大分類CD = 0"
	xStr = xStr & "    AND 企業食材CD <> ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	If apSearchCopyDest_ChkToriatukai <> 1 Then
		xStr = xStr & "    AND EXISTS ("
		xStr = xStr & "     SELECT 'X' FROM VM_店舗使用食材一覧_2018 AS VM_店舗使用食材一覧 WITH(NOLOCK)"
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
	If apSearchCopyDest_ChkToriatukai <> 1 Then
		xStr = xStr & " LEFT LOOP JOIN"
	Else
		xStr = xStr & " LEFT JOIN"
	End If
	xStr = xStr & " (SELECT 企業CD,店舗CD,COUNT('X') 現行食材登録件数 FROM M_店舗仕入単価設定 WITH(NOLOCK)"
	xStr = xStr & "  WHERE 仕入先CD = 0"
	xStr = xStr & "    AND 大分類CD = 0"
	xStr = xStr & "    AND 企業食材CD <> ''"
	xStr = xStr & "    AND 開始日 = '0000/00/00'"
	If apSearchCopyDest_ChkToriatukai <> 1 Then
		xStr = xStr & "    AND EXISTS ("
		xStr = xStr & "     SELECT 'X' FROM VM_店舗使用食材一覧_2018 AS VM_店舗使用食材一覧 WITH(NOLOCK)"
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
	Select Case apSearchCopyDest_KakakuSettei
	Case 2	'未設定
		xStr = xStr & " WHERE ISNULL(現行仕入先登録件数,0) = 0"
		xStr = xStr & " AND ISNULL(現行仕入先大分類登録件数,0) = 0"
		xStr = xStr & " AND ISNULL(現行仕入先食材登録件数,0) = 0"
		xStr = xStr & " AND ISNULL(現行大分類登録件数,0) = 0"
		xStr = xStr & " AND ISNULL(現行食材登録件数,0) = 0"
	Case 3	'設定済
		xStr = xStr & " WHERE ISNULL(現行仕入先登録件数,0) > 0"
		xStr = xStr & " OR ISNULL(現行仕入先大分類登録件数,0) > 0"
		xStr = xStr & " OR ISNULL(現行仕入先食材登録件数,0) > 0"
		xStr = xStr & " OR ISNULL(現行大分類登録件数,0) > 0"
		xStr = xStr & " OR ISNULL(現行食材登録件数,0) > 0"
	End Select
	
	afGetSakiKensuTempoSql = xStr
	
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
Dim xPage				'現在ページ
Dim xPageMax			'総ページ数
Dim xKensuInfomation	'件数情報
Dim xVisibleBtnPrev		'前のデータボタン表示スタイル
Dim xVisibleBtnNext		'次のデータボタン表示スタイル
Dim xIdx
	If apSearchCopyDest_SetteiTani=1 Then
		xLabel = "FCｵｰﾅｰ名"
	Else
		xLabel = "店舗名"
	End If
	' 現在ページ
	xPage = CInt(apSearchCopyDest_RcdNumber/CInt(apSearchCopyDest_DispMaxCnt)) + 1
	' 総ページ数
	xPageMax = (apSearchCopyDest_Cnt + CInt(apSearchCopyDest_DispMaxCnt) - 1) \ CInt(apSearchCopyDest_DispMaxCnt)
	' 件数情報
	xKensuInfomation = "件数：" & apSearchCopyDest_Cnt & "件"
	xKensuInfomation = xKensuInfomation & "（<select id=""selPage_Copy"" class=""selNum2"" onchange=""asjMovePage_Copy(this.value)"">"
	For xIdx = 1 To xPageMax
		If xIdx = xPage Then
			xKensuInfomation = xKensuInfomation & "<option value=""" & xIdx & """ selected>" & xIdx & "</option>"
		Else
			xKensuInfomation = xKensuInfomation & "<option value=""" & xIdx & """>" & xIdx & "</option>"
		End If
	Next
	xKensuInfomation = xKensuInfomation & "</select>/" & xPageMax & "）"

	'ページ遷移ボタン表示制御
	If apSearchCopyDest_Result = BUTTON_BACK Or apSearchCopyDest_Result = BUTTON_BOTH Then
		xVisibleBtnPrev = "visible"
	Else
		xVisibleBtnPrev = "hidden"
	End If
	If apSearchCopyDest_Result = BUTTON_NEXT Or apSearchCopyDest_Result = BUTTON_BOTH Then
		xVisibleBtnNext = "visible"
	Else
		xVisibleBtnNext = "hidden"
	End If
%>
	<div id="divKensakuKekkaKensu">
		<input type="hidden" id="hidSearchCopyDest_DispMaxCnt" value="<% = apSearchCopyDest_DispMaxCnt %>" />
		<input type="hidden" id="hidSearchCopyDest_RcdNumber" value="<% = apSearchCopyDest_RcdNumber %>" />
		<table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth">
		<tr>
			<td class="sub_cell_header" style="padding:0">
				<table width="100%">
				<tr>
					<td width="70px" class="common_search_cell_title">検索結果</td>
					<td width="97px" class="common_search_cell_title">
						<img src="<% = G_CON_IMG_BTN_SUB_PREV_DATA %>" id="btnSearchCopyDestPrev" alt="前のデータ" class="img_button"
						 onclick="asjMovePrevPage_Copy();" style="visibility:<% = xVisibleBtnPrev %>;" />
					</td>
					<td class="common_search_cell_title"><% = xKensuInfomation %></td>
					<td width="97px" class="common_search_cell_title">
						<img src="<% = G_CON_IMG_BTN_SUB_NEXT_DATA %>" id="btnSearchCopyDestNext" alt="次のデータ" class="img_button"
						 onclick="asjMoveNextPage_Copy();" style="visibility:<% = xVisibleBtnNext %>;" />
					</td>
				</tr>
				</table>
			</td>
		</tr>
		</table>
	</div>
	<div id="divCopyDestination" style="padding-bottom:40px;">
		<table class="tbl_radius tbl_shadow tbl_border common_search_tbl_margin tablewidth">
		<colgroup>
			<col >
			<col width="50px">
			<col width="60px">
			<col width="50px">
			<col width="65px">
			<col width="55px">
			<col width="26px">
		</colgroup>
		<tr>
			<td class="sub_cell_header" style="padding:0" colspan="7">
				<table width="100%">
				<tr>
					<td width="70px" class="common_search_cell_title txt_left">■複写先</td>
					<td class="common_search_cell_title">&nbsp;	</td>
					<td width="82px" class="common_search_cell_title">
						<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL%>" class="img_button" alt="全選択" onclick="asjSelectAll_Copy();">
					</td>
					<td width="82px" class="common_search_cell_title">
						<img src="<% = G_CON_IMG_BTN_SUB_SELECT_ALL_CANCEL%>" class="img_button" alt="全選択解除" onclick="asjSelectAllCancel_Copy();">
					</td>
				</tr>
				</table>
			</td>
		</tr>
		<tr>
			<td class="sub_cell_header" rowspan="2"><%= xLabel %></td>
			<td class="sub_cell_header" style="border-bottom:1px #ff3333 solid" colspan="3">現行仕入先登録件数</td>
			<td class="sub_cell_header" rowspan="2">現行大分類<br />登録件数</td>
			<td class="sub_cell_header" rowspan="2">現行食材<br />登録件数</td>
			<td class="sub_cell_header" rowspan="2">選択</td>
		</tr>
		<tr>
			<td class="sub_cell_header" style="border-top:1px #ff3333 solid">&nbsp;</td>
			<td class="sub_cell_header cell_right">＋ 大分類</td>
			<td class="sub_cell_header cell_right">＋ 食材</td>
		</tr>
<%
	Dim xCopyTargetList
	Dim xTmp
	xCopyTargetList = Split(Trim(CStr(Request("CopyTarget"))), ",")
	If apSearchCopyDest_Cnt > 0 Then
		Dim xCd
		Dim xName
		Dim xGenkouShiiresakiKensu
		Dim xGenkouShiiresakiKensuAddDaibunrui
		Dim xGenkouShiiresakiKensuAddSyokuzai
		Dim xGenkouDaibunruiKensu
		Dim xGenkouSyokuzaiKensu
		Dim xChecked
		
		For xIdx = 0 To UBound(apSearchCopyDest_Tbl, 2)
			xCd = CStr(apSearchCopyDest_Tbl(0, xIdx))
			xName = CStr(apSearchCopyDest_Tbl(1, xIdx))
			xGenkouShiiresakiKensu = afGetKensuHtmlText(apSearchCopyDest_Tbl(2, xIdx))
			xGenkouShiiresakiKensuAddDaibunrui = afGetKensuHtmlText(apSearchCopyDest_Tbl(3, xIdx))
			xGenkouShiiresakiKensuAddSyokuzai = afGetKensuHtmlText(apSearchCopyDest_Tbl(4, xIdx))
			xGenkouDaibunruiKensu = afGetKensuHtmlText(apSearchCopyDest_Tbl(5, xIdx))
			xGenkouSyokuzaiKensu = afGetKensuHtmlText(apSearchCopyDest_Tbl(6, xIdx))
			xChecked = ""
			If IsArray(xCopyTargetList) Then
				For xTmp = 0 To UBound(xCopyTargetList)
					If CStr(xCopyTargetList(xTmp)) = CStr(xCd) Then
						xChecked = " checked"
						Exit For
					End If
				Next
			End If
%>
		<tr>
			<td class="sub_cell_field cell_left"><% = xName %></td>
			<td class="sub_cell_field cell_right"><% = xGenkouShiiresakiKensu %></td>
			<td class="sub_cell_field cell_right"><% = xGenkouShiiresakiKensuAddDaibunrui %></td>
			<td class="sub_cell_field cell_right"><% = xGenkouShiiresakiKensuAddSyokuzai %></td>
			<td class="sub_cell_field cell_right"><% = xGenkouDaibunruiKensu %></td>
			<td class="sub_cell_field cell_right"><% = xGenkouSyokuzaiKensu %></td>
			<td class="sub_cell_field cell_center"><input type="checkbox" class="chkCopyTarget" value="<% = xCd %>"<% = xChecked %> /></td>
		</tr>
<%
		Next
	End If
%>
		</table>
	</div>
<%
End Sub

Function afGetKensuHtmlText(ByVal vValue)
	If vValue > 0 Then
		afGetKensuHtmlText = "<span style=""color:red"">" & cfChgKingaku(vValue) & "</span>"
	Else
		afGetKensuHtmlText = cfChgKingaku(vValue)
	End If
End Function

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
