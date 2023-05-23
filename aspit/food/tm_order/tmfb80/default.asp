<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.5.11 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.05.09 新規作成 by 内田
'*              : Rev 14.12.25 include変更、レイヤーの上部に更新ボタンを追加 by 森川
'*              : Rev 20.10.29 No.134 配送確認カレンダー画面のタブレット対応（s-1057） by 鈴木
'*  更新履歴    : Rev 23.5.11  V2A9-339 配送締時間設定（臨時）へのアラート機能追加(s-1150) by 村山
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/chiku/ChikuSelect_js.asp"-->


<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfb80/const.asp"-->
<!--#INCLUDE FILE="../tmfb80/default_html.asp"-->
<!--#INCLUDE FILE="../tmfb80/default_js.asp"-->
<!--#INCLUDE FILE="../tmfb80/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmfb80/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmfb80/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmfb80/meisai_vbs.asp"-->
<%
SESSION("PROCID") = "tmfb80"		'値はTXX990のような形式のプログラムID
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_NORMAL


Call asInitialize_Default()


'フォルダ説明
'　================================================================
'　|
'　|●images
'　|　このプログラムでのみ利用する画像ファイルを配置する。
'　|
'　================================================================
'
'
'ファイル説明
'　================================================================
'　|
'　|●default_***.asp
'　|　画面処理と表示の制御、全画面共通の処理
'　|
'　|●meisai_***.asp
'　|　明細検索、表示画面の処理
'　|
'　|●meisaiInsert_***.asp
'　|　新規登録レイヤ表示後の処理
'　|　・meisaiInsert_layer_ajax.asp			//検索画面
'　|　・meisaiInsert_layer_ajax_search.asp	//検索処理・明細表示
'　|　・meisaiInsert_layer_ajax_update.asp	//更新・締時間取得処理
'　|
'　|●const.asp
'　|　各種定数および、定数的に使用するモジュールグローバル変数を宣言
'　|
'　|●command.asp
'　|　画面コマンドボタン部のHTML
'　|
'　|●error.asp
'　|　エラー画面のHTML
'　|
'　|●tmfb80.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
%>
