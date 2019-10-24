<!-- default_Default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../tsf260/default_Common.asp"-->
<!--#INCLUDE FILE="../tsf260/default_Control.asp"-->
<!--#INCLUDE FILE="../tsf260/download_Default.asp"-->
<!--#INCLUDE FILE="../tsf260/pattern_Default.asp"-->
<%
'************************************************************************
'*	ファイル名		: default_Default.asp
'*	機能概要		: 入荷予定・実績ダウンロード：処理起点aspから呼ばれる共通asp/メイン制御処理
'*	備考			: 定番処理（セッション関連）と主処理のCallを担当
'*  更新履歴		: Rev 13.4.24  No.12_040 広島駅弁当 新規作成 by 吉村
'*                  : Rev 14.2.13   複数便対応 by 森川
'*                  : Rev 14.5.15  部門なしでも画面表示対応 by 福岡
'************************************************************************
'■変数宣言(入荷予定・実績ダウンロード)
Dim apstrTitle				'タイトル文字列
Dim apblnIsError			'エラーモード（致命的エラーの場合にTrue）

' Add -S- Rev 14.5.15
CONST P_CON_PROGRAM_ID = "TSF260"   'プログラムID
Const P_CON_SUB_TITLE_ID = 18004	'サブタイトルID
Const P_CON_SUB_TITLE_NO = 0	    'サブタイトル枝番

Dim apstrTitle_SubTitle				'サブタイトル文字列
' Add -E- Rev 14.5.15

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

' デバッグモード向け共通処理呼出
Call csCollectDebugInformation(apblnDebugMode, apDebugInformation)

' Add -S- Rev 14.5.15
If cfConnectDatabase Then
	apstrTitle_SubTitle = cfGetSubTitle(P_CON_SUB_TITLE_ID, P_CON_SUB_TITLE_NO, P_CON_PROGRAM_ID, apblnDebugMode)
	'DB接続解除
	Call cfCloseDatabase
Else
    apblnIsError = True
End If
' Add -E- Rev 14.5.15

'●主処理のCall

Select Case cfNullToDefault(Trim(CStr(Request("hidDispMode"))), "0")
Case "0"
	'入荷予定・実績ダウンロード
	apstrTitle = "入荷予定・実績ダウンロード"
	Call asDownloadMain()
Case Else
	'入荷予定・実績パターン設定
	apstrTitle = "入荷予定・実績パターン設定"
	Call asPatternMain()
End Select
%>
