<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 14.10.21 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル
'*  備考        : 
'*  更新履歴    : Rev 13.7.4 新規作成 by 高木
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*  特記事項    : ★★★★★★★★★★★★★★★★★★★★★
'*              : ★ 次回改修時にexe呼び出し個所を改修し、★
'*              : ★ このコメントを削除する事             ★
'*              : ★★★★★★★★★★★★★★★★★★★★★
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	

<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->

<!--#INCLUDE FILE="../tafa40/const.asp"-->
<!--#INCLUDE FILE="../tafa40/default_html.asp"-->
<!--#INCLUDE FILE="../tafa40/default_js.asp"-->
<!--#INCLUDE FILE="../tafa40/default_vbs.asp"-->

<!--#INCLUDE FILE="../tafa40/meisai_html.asp"-->
<!--#INCLUDE FILE="../tafa40/meisai_js.asp"-->
<!--#INCLUDE FILE="../tafa40/meisai_vbs.asp"-->


<%
SESSION("PROCID") = "TAFA40"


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
'　|　明細表示画面の処理
'　|
'　|●upload_iframe_***.asp
'　|　ファイルのアップロード処理、履歴画面の呼び出し
'　|
'　|●uploadhistory_ajax_***.asp
'　|　アップロード履歴画面の処理
'　|
'　|●const.asp
'　|　各種定数を宣言
'　|
'　|●command.asp
'　|　画面コマンドボタン部のHTML
'　|
'　|●error.asp
'　|　エラー画面のHTML
'　|
'　|●tapa40.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
%>
