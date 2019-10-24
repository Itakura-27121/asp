<!-- default_Default.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bunseki_group/BunsekiGroupSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bunseki_group/BunsekiGroupSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_group/MenuGroupSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_group/MenuGroupSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bumon/MenuBumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bumon/MenuBumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bunrui/MenuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bunrui/MenuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/gyotai/GyotaiSearch_js.asp"-->
<!--#INCLUDE FILE="../tafa60/default_Common.asp"-->
<!--#INCLUDE FILE="../tafa60/default_Control.asp"-->
<!--#INCLUDE FILE="../tafa60/download_Default.asp"-->
<!--#INCLUDE FILE="../tafa60/pattern_Default.asp"-->
<!--#INCLUDE FILE="../tafa60/convert_default.asp"-->
<!--#INCLUDE FILE="../tafa60/common_vbscript.asp"-->
<%
'************************************************************************
'*	ファイル名		: default_Default.asp
'*	機能概要		: 売上データダウンロード：処理起点aspから呼ばれる共通asp/メイン制御処理
'*	備考			: 定番処理（セッション関連）と主処理のCallを担当
'*  更新履歴		: Rev 13.7.22  新規作成 by 佐藤
'*                  : Rev 14.10.21 includeファイルの変更  by 末永
'*                  : Rev 17.2.3   No.16_071 売上データダウンロード検索条件制御 by 江崎
'*                  : Rev 18.7.24  No.18_034 売上データダウンロード項目追加の件②(s-853) by 松尾み
'************************************************************************
'■変数宣言(売上データダウンロード)
Dim apstrTitle				'タイトル文字列
Dim apstrSubTitle			'サブタイトル文字列
Dim apblnIsError			'エラーモード（致命的エラーの場合にTrue）


'●定番処理
'セッションの値設定
Call cfSessionSet

'セッションチェック
If Not cfValidateSessionConnection() Then
   Err.Raise 9999, , "Session Timeout"
End If

'現在ユーザがこの画面を使用可能でなければエラー画面に遷移する
If Not(apblnDebugMode) Then
	Call csCheckUseFunction(SESSION("PROCID"))
End If

'●主処理のCall

Select Case cfNullToDefault(Trim(CStr(Request("hidDispMode"))), "0")
Case "0"
	'売上データダウンロード
	apstrTitle = "売上データダウンロード"
	Call asDownloadMain()
Case "1"
	'売上データパターン設定
	apstrTitle = "売上データパターン設定"
	Call asPatternMain()
Case Else
	'売上データ変換表設定
	apstrTitle = "売上データ変換表設定"
	Call asConvertMain()	
	
End Select
%>
