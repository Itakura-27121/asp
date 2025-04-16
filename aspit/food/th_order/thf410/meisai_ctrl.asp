<%@ Language=VBScript %>
<% Option Explicit %>
<%Response.Buffer = TRUE%>
<%
Dim rptServer
Dim fName
Dim bRunSuccess
Dim bHeaderAdded
Dim iWhichRpt
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_order.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common/haisocommon2.asp"-->
<!--#INCLUDE FILE="../../common/dispStatus.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="UserActionLog.asp"-->
<!--#INCLUDE FILE="common_vbs.asp"-->
<!--#INCLUDE FILE="common_js.asp"-->
<!--#INCLUDE FILE="meisai_common_vbs.asp"-->

<%
'************************************************************************
'*  ファイル名  : meisai_ctrl.asp
'*  版数        : 007
'*  機能概要    : 発注量計算の明細画面を作成
'*  備考        :
'*  更新履歴    : Rev 12.10.22  新規作成 by tamura
'*              : Rev 14.2.14   棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*              : Rev 14.7.2    確認処理の追加対応 by 吉村
'*              : Rev 15.1.5    No.14_040 新受発注対応 by 安田
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = TH_CSS %>">
<link rel="StyleSheet" type="text/css" href="<% = P_CON_CSS_THF410 %>">
<title><%=P_CON_TITLE%></title>
</head>

<%
	'--- セッションチェック
	If Not(cfSessionCheck_t) Then
		Response.End()
	End If
	
	'--- 引数情報取得
	call asRequestSet

	'DB接続
	If Not cfConnectDatabase() Then
		call asKoushinHTML(99,"")
		Response.End()
	End If
	
	'主処理
	Call asMain
	
	'DB接続解除
	Call cfCloseDatabase
%>

<%
Sub asMain()
'************************************************************************
'*  関数名      : asMain() 
'*  機能概要    : ﾒｲﾝ処理
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.10.22 新規作成 by tamura
'*              : Rev 14.2.14  棚卸未実施、未検品/使用数ﾏｲﾅｽチェック機能追加(M_棚卸カレンダー加味) by tamura
'*              : Rev 14.7.2   確認処理の追加対応 by 吉村
'*              : Rev 15.1.5   No.14_040 新受発注対応 by 安田
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
Dim xlngHacchuBunruiCD
    xlngHacchuBunruiCD = CLng(apintSelBunrui)

	Select Case apintPhase
		Case 0		'予測結果表示ボタン押下遷移
		
			'◆◆◆◆◆◆◆操作ログ出力(検索開始)◆◆◆◆◆◆◆
			Call asPutUserActionLog_Search_Start(0, apintHyojiKensu, aplngTenpoCd, aplngBumonCd, apintSelBunrui, apintSelShiire)
			
			'選択店舗のValue値変換
			if not afGetSelectedTenpoValueFeedBack(aplngTenpoCd,aplngTenpoCd) then
				call asKoushinHTML(apintError,"")
				Exit Sub
			end if
			
            If CLng(aplngBumonCd) = 0 then
                If Not afValidateExistsBumon() then
                    call asKoushinHTML(apintError,"")
                    Exit Sub
                End If
            Else
                If xlngHacchuBunruiCD <> 0 And xlngHacchuBunruiCD <> 99998 And xlngHacchuBunruiCD <> 99999 Then
                    '部門CDと発注分類CDとの妥当性検証処理
                    If Not afValidateBumonHacchuBunrui() Then
                        call asKoushinHTML(apintError,"")
                        Exit Sub
                    End If
                End If
            End If
			
			'指定条件検索 (ID取得)
			If Not afGetHacchuKeisanShiteiJyokenF() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If
			
			if apstrID = "" then
				'検索データなし
				call asKoushinHTML(90,"")
				Exit Sub
			end if
		
			'WK一時作成
			If Not afInsTempWK() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If
			
			'未検品データ存在チェック
			If Not afIsExistsMikenpin() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If

			'データ取得処理
			If Not afGetTempWK() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If

			'売上日データ存在チェック
			If Not afGetUriageDataNoneDayExsistFlag() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If
			
			'◆◆◆◆◆◆◆操作ログ出力(検索終了)◆◆◆◆◆◆◆ページ移動時は出力対象外
			Call asPutUserActionLog_Search_End(aplngRecCnt)
			
			'明細表示
			call asMakeMeisaiHTML
	
		Case 1		'発注数量計算ボタン押下遷移
		
			' 操作監視履歴に開始を記録
			If PG_KANSHI = "ON" Then
				Call cfSrchWriteLog(false, apstrSysDate)
			End If
			
			'◆◆◆◆◆◆◆操作ログ出力(検索開始)◆◆◆◆◆◆◆
			Call asPutUserActionLog_Search_Start(1, apintHyojiKensu, aplngTenpoCd, aplngBumonCd, apintSelBunrui, apintSelShiire)
					
			'選択店舗のValue値変換
			if not afGetSelectedTenpoValueFeedBack(aplngTenpoCd,aplngTenpoCd) then
				call asKoushinHTML(apintError,"")
				Exit Sub
			end if
			
            If CLng(aplngBumonCd) = 0 then
                If Not afValidateExistsBumon() then
                    call asKoushinHTML(apintError,"")
                    Exit Sub
                End If
            Else
                If xlngHacchuBunruiCD <> 0 And xlngHacchuBunruiCD <> 99998 And xlngHacchuBunruiCD <> 99999 Then
                    '部門CDと発注分類CDとの妥当性検証処理
                    If Not afValidateBumonHacchuBunrui() Then
                        call asKoushinHTML(apintError,"")
                        Exit Sub
                    End If
                End If
            End If
			
			'H_発注量計算指定条件F登録 - ID取得
			If Not afInsHacchuKeisanShiteiJyokenF() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If
			'thp400.exe起動
			If Not afExecuteBatch Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If
			'Call asRunExe()
			
		Case 2	'ページ移動時処理押下処理			
			'WK一時更新
			If Not afUpdTempWK() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If
	
			'H_発注量計算食材F データ取得処理
			If Not afGetTempWK() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If
			
			'明細表示
			call asMakeMeisaiHTML
			
		Case 3	'更新押下時処理					
			'WK一時更新
			If Not afUpdTempWK() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If
			
			'H_発注量計算食材F更新
			If Not afUpdHacchuryoKeisanSyokuzaiF() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If			
			
			'発注F更新用WK作成
			If Not afInsWK() Then
				if apintError = 12 then
					call asErrorChkHTML()
				else
					call asKoushinHTML(apintError,"")
				end if
				Exit Sub
			End If	
			
			'◆◆◆◆◆◆◆操作ログ出力(更新開始)◆◆◆◆◆◆◆
			Call asPutUserActionLog_Update_Start()
	
			'発注データ登録(H_発注F or H_発注予定F)
			If Not afInsHacchuData() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If
		
			if apErrCnt = 0 then
				call asKoushinHTML(2,"")
			else
				call asTimeoutHTML()
			end if
		
		Case 100   'EXE処理終了:正常終了(100)	
			'WK作成
			If Not afInsTempWK() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If
				
			'未検品データ存在チェック
			If Not afIsExistsMikenpin() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If

			'H_発注量計算食材F データ取得処理
			If Not afGetTempWK() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If
			
			'売上日データ存在チェック
			If Not afGetUriageDataNoneDayExsistFlag() Then
				call asKoushinHTML(apintError,"")
				Exit Sub
			End If
			
			'◆◆◆◆◆◆◆操作ログ出力(検索終了)◆◆◆◆◆◆◆ページ移動時は出力対象外
			Call asPutUserActionLog_Search_End(aplngRecCnt)
			
			'明細表示
			call asMakeMeisaiHTML
			
		Case 998	'EXE処理終了:データ無し
			call asKoushinHTML(91,"")
			exit sub
			
		Case else	'EXE処理終了:エラー(999)
			call asKoushinHTML(99,"")
			exit sub
			
	End Select
	
End Sub


Function afValidateExistsBumon()
'************************************************************************
'*  関数名      : afValidateExistsBumon
'*  機能概要    : 店舗の部門存在判定検証処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 部門CDが0の時に呼び出す想定
'*              : 部門マスタが存在するならば、部門の指定は必須なので不正
'*              : 異常時はログ出力＆apintErrorへの結果コード設定を実施
'*              : ★★★注意★★★
'*              : この関数を修正する場合、th_order配下の他機能の同名関数も修正が必要
'*              : ・thf020\meisai_ajax.asp
'*              : ・thf170\meisai_ajax_search.asp
'*              : ・thf410\meisai_ctrl.asp ※このファイル
'*  更新履歴    : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode
    
    afValidateExistsBumon = False
    
    Set xParameterList = New ParameterList
    
    xSql = "SELECT * FROM [M_部門] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [店舗CD] = ?"
    xSql = xSql & " AND [終了日付] >= ?"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)          '店舗CD
    Call xParameterList.AddVarchar(Request("Select_Common_KitenDay"), 10)   '終了日付
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateExistsBumon(meisai_ctrl.asp)", Session("PROCID"), agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '不正
        apintError = 97
        Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ctrl.asp):部門の指定は必須です。", "Error", Session("PROCID"))
        Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ctrl.asp):REQUEST_METHOD        ＝ " & Request.ServerVariables("REQUEST_METHOD"), "Error", Session("PROCID"))
        Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ctrl.asp):Request.Form          ＝ " & Request.Form, "Error", Session("PROCID"))
    Case SQL_DATA_NONE
        'ＯＫ
        afValidateExistsBumon = True
    Case Else
        'SQL_NG
        apintError = 99
    End Select
    Set xParameterList = Nothing
    
End Function

Function afValidateBumonHacchuBunrui()
'************************************************************************
'*  関数名      : afValidateBumonHacchuBunrui
'*  機能概要    : 部門CDと発注分類CDとの妥当性検証処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 部門CDと発注分類CDの両方が指定された時に呼び出す想定
'*              : 部門CDによって発注分類CDが制限されるケースで、定義外の組み合わせならば不正
'*              : 異常時はログ出力＆apintErrorへの結果コード設定を実施
'*              : ★★★注意★★★
'*              : この関数を修正する場合、th_order配下の他機能の同名関数も修正が必要
'*              : ・thf020\meisai_ajax.asp
'*              : ・thf110\meisai_ajax.asp
'*              : ・thf170\meisai_ajax_search.asp
'*              : ・thf410\meisai_ctrl.asp ※このファイル
'*  更新履歴    : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
Dim xSql
Dim xParameterList
Dim xResultCode
Dim intHacchuBunruiTempoGyotaiKubun
    
    afValidateBumonHacchuBunrui = False
    
    If CLng(left(apintSyokiSelBunrui,1)) = P_CON_HACCHUBUNRUI_GYOTAI Then 'テーブル定義上：業態発注分類→0、店舗発注分類→1
        intHacchuBunruiTempoGyotaiKubun = 0
    Else
        intHacchuBunruiTempoGyotaiKubun = 1
    End If
    
    Set xParameterList = New ParameterList
    
    xSql = "SELECT * FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
    xSql = xSql & " WHERE [企業CD] = ?"
    xSql = xSql & " AND [発注分類表示制御使用ﾌﾗｸﾞ_部門] = 1"
    Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)   '企業CD
    
    xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateBumonHacchuBunrui(meisai_ctrl.asp)", Session("PROCID"), agblnDebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
        '検査続行
        xParameterList.Clear()
        
        xSql = "SELECT * FROM [M_部門発注分類選択] WITH(NOLOCK)"
        xSql = xSql & " WHERE [企業CD] = ?"
        xSql = xSql & " AND [店舗CD] = ?"
        xSql = xSql & " AND [部門CD] = ?"
        xSql = xSql & " AND [発注分類CD] = ?"
        xSql = xSql & " AND [業店判断ﾌﾗｸﾞ] = ?"
        xSql = xSql & " AND EXISTS "
        xSql = xSql & "(SELECT * FROM [M_発注ｺﾝﾄﾛｰﾙ] WITH(NOLOCK)"
        xSql = xSql & " WHERE [M_発注ｺﾝﾄﾛｰﾙ].[企業CD] = [M_部門発注分類選択].[企業CD]"
        xSql = xSql & " AND [M_発注ｺﾝﾄﾛｰﾙ].[発注分類表示制御使用ﾌﾗｸﾞ_部門] = 1"
        xSql = xSql & ")"
        Call xParameterList.AddNumeric(Session("Wk_ComCd"), 8, 0)       '企業CD
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)              '店舗CD
        Call xParameterList.AddNumeric(aplngBumonCd, 4, 0)              '部門CD
        Call xParameterList.AddNumeric(Right(apintSelBunrui,4), 4, 0)   '発注分類CD
        Call xParameterList.AddNumeric(intHacchuBunruiTempoGyotaiKubun, 1, 0) '業店判断ﾌﾗｸﾞ
        
        xResultCode = cfIsExistData_CPT(xSql, xParameterList, "afValidateBumonHacchuBunrui(meisai_ctrl.asp)", Session("PROCID"), agblnDebugMode)
        Select Case xResultCode
        Case SQL_SUCCESS
            'ＯＫ
            afValidateBumonHacchuBunrui = True
        Case SQL_DATA_NONE
            '不正
            apintError = 98
            Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ctrl.asp):選択した部門-発注分類の設定が存在しません。", "Error", Session("PROCID"))
            Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ctrl.asp):部門CD                ＝ " & aplngBumonCd, "Error", Session("PROCID"))
            Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ctrl.asp):発注分類CD            ＝ " & Right(apintSelBunrui,4), "Error", Session("PROCID"))
            Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ctrl.asp):REQUEST_METHOD        ＝ " & Request.ServerVariables("REQUEST_METHOD"), "Error", Session("PROCID"))
            Call csOutputLogTxt(err.number, "afValidateExistsBumon(meisai_ctrl.asp):Request.Form          ＝ " & Request.Form, "Error", Session("PROCID"))
        Case Else
            'SQL_NG
            apintError = 99
        End Select
    Case SQL_DATA_NONE
        'ＯＫ
        afValidateBumonHacchuBunrui = True
    Case Else
        'SQL_NG
        apintError = 99
    End Select
    Set xParameterList = Nothing
    
End Function
%>