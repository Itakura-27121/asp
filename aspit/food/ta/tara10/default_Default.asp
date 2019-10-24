<!-- default_Default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../tara10/default_Common.asp"-->
<!--#INCLUDE FILE="../tara10/default_Control.asp"-->
<!--#INCLUDE FILE="../tara10/default_View.asp"-->
<!--#INCLUDE FILE="../tara10/report_View.asp"-->
<!--#INCLUDE FILE="../tara10/report_js.asp"-->
<%
'************************************************************************
'*	ファイル名		: default_Default.asp
'*	機能概要		: 週間管理報告書：処理起点aspから呼ばれる共通asp/メイン制御処理
'*	備考			: 定番処理（セッション関連）と、主処理を担当
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************
'■モジュール定数
Const P_CON_TENPO_SEL_MAX		= 50	'店舗選択最大数（JavaScriptで店舗選択数チェック）
Const P_CON_INTERVAL_MSEC		= 5000	'処理率チェック間隔

'■変数宣言(タイトル)
Dim apstrTitle				'タイトル文字列
	apstrTitle = "週間管理報告書"

'■変数宣言(週間管理報告書)
Dim apintTenpoKbn		'店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て)
Dim apstrKitenDay		'月度開始日
Dim apstrDefaultDateF	'対象期間開始日初期値
Dim apstrDefaultDateT	'対象期間終了日初期値
Dim apblnExistFcTenpo	'FC店舗が存在する場合True
Dim apblnIsError		'エラーモード（致命的エラーの場合にTrue）


'●定番処理
'セッションの値設定
Call cfSessionSet

'セッションチェック
If Not cfSessionCheck_t() Then
	Response.End()
End If

'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
If Not(apblnDebugMode) Then
	Call csCheckUseFunction(SESSION("PROCID"))
End If

'●主処理のCall

'Select Case XXXXXX
'Case Xxxxxx
'	Call asXxxxxxMain()
'Case Else
	Call asReportMain()
'End Select

Sub asReportMain()
'************************************************************************
'*	関数名			: Sub asReportMain
'*	機能概要		: 週間管理報告書メイン処理
'*	引数			: 無し
'*	備考			:
'*  更新履歴		: Rev 13.3.6   No.12_043 虎コーポレーション 新規作成 by 吉村
'************************************************************************
Dim xintKessanDay		'決算日
Dim xintGatsudoFlg		'月度ﾌﾗｸﾞ
Dim xintWeekFirstDay	'週初曜日
Dim xintUriageInitFlg	'売上初期日付
Dim xGatsudo			'月度
Dim xEndDay				'月度終了日
	
	'変数初期化
	apintTenpoKbn     = 0	'店舗区分(0:店舗)
	
	'DB接続
	If Not(cfConnectDatabase) Then
		apblnIsError = True
		apstrMessage = MSG_ERR001
		apstrDetail = "asReportMain(default_Default.asp):" & err.Description
		Call asErrorLogTxt(apstrDetail)
		Call asCreateErrorHtml()
		Exit Sub
	End If
	
	
	'企業マスタの情報を取得
	If Not(afGetKigyoInfo(xintKessanDay, xintGatsudoFlg, xintWeekFirstDay, xintUriageInitFlg)) Then
		apblnIsError = True
		Call cfCloseDatabase
		Call asCreateErrorHtml()
		Exit Sub
	End If
	
	'FC店舗の有無を取得
	If Not(afGetExistFcTenpo(apblnExistFcTenpo)) Then
		apblnIsError = True
		Call cfCloseDatabase
		Call asCreateErrorHtml()
		Exit Sub
	End If
	
	'月度開始日を取得
	Call csGetGetudo(cfSetDatetime, xintKessanDay, xintGatsudoFlg, xGatsudo)
	Call csGetGetudoDate(xGatsudo, xintKessanDay, xintGatsudoFlg, apstrKitenDay, xEndDay)
	
	'対象期間開始日、対象期間終了日の初期値を取得
	If xintUriageInitFlg = 1 Then
		apstrDefaultDateF = DateAdd("d", -7, apstrSysDate)
	Else
		apstrDefaultDateF = DateAdd("d", -6, apstrSysDate)
	End If
	apstrDefaultDateF = DateAdd("d", (-1) * ((Weekday(apstrDefaultDateF) - xintWeekFirstDay + 7) Mod 7), apstrDefaultDateF)
	apstrDefaultDateT = DateAdd("d", 6, apstrDefaultDateF)
	'Call asOutputDebugModeLogMessage("xintUriageInitFlg=[" & xintUriageInitFlg & "], xintWeekFirstDay=[" & xintWeekFirstDay & "], apstrDefaultDateF=[" & apstrDefaultDateF & "]")
	
	
	'表示店舗一覧のマスタテーブルをチェック
	If Not cfCheckSelectBoxMaster(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, False) Then
		apblnIsError = True
		Call cfCloseDatabase
		Call asCreateErrorHtml()
		Exit Sub
	End If
	'店舗リストの存在チェック
	If Not cfIsExsistTenpoList(apintFcMode, apstrLogonKigyoCd, apstrLogonUserId, apintTenpoKbn, apstrKitenDay, False) Then
		apblnIsError = True
		'店舗マスタが登録されていません
		apstrMessage = Replace(MSG_INF005,"{0}","店舗")
		Call cfCloseDatabase
		Call asCreateErrorHtml()
		Exit Sub
	End If
	
	'DB接続解除
	Call cfCloseDatabase
	
	'HTMLを作成
	Call asCreateHtml()
	
End Sub

%>
