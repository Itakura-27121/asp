<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.12.22 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「食材登録ルールマスタ」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13.10.22 新規作成 by 峰永
'*              : Rev 14.6.16  「商品情報管理更新権限区分」追加対応 by 森川
'*              : Rev 15.8.10  ルールの登録・更新時におけるでルールＮＧチェックにバグがあったので修正 by 吉村
'*              : Rev 18.12.3  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 藤本
'*              : Rev 19.10.17 「小数発注」、「備考」、「配送パターン」の文言追加 by 小川
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->                      <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->             <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->                      <% 'JavaScript標準関数ファイル %>

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfj30/const.asp"-->
<!--#INCLUDE FILE="../tmfj30/default_html.asp"-->
<!--#INCLUDE FILE="../tmfj30/default_js.asp"-->
<!--#INCLUDE FILE="../tmfj30/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmfj30/pattern_html.asp"-->
<!--#INCLUDE FILE="../tmfj30/pattern_js.asp"-->
<!--#INCLUDE FILE="../tmfj30/pattern_vbs.asp"-->


<%
SESSION("PROCID") = "TMFJ30"		'値はTXX990のような形式のプログラムID
apstrLogName = SESSION("PROCID")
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
'　|●meisai_layer_ajax.asp
'　|　データCRUD処理(Ajax)
'　|
'　|●pattern_***.asp
'　|　検索・明細の表示処理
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
'　|●tmfj30.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
%>
