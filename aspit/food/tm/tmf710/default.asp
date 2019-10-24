<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 14.7.4 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(仕入先ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.3.10 新規作成 by tamura
'*              : Rev 14.6.2  レイアウト調整 by tamura
'*              : Rev 14.6.24 選択営業所解除かつ未締データ存在時、メッセージ表示対応 by tamura
'*              : Rev 14.7.4  レイアウト調整 by tamura
'************************************************************************
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
' ⇒共通セレクトボックス・検索レイヤーを使用しない場合、selectbox_paramを削除してください
' ⇒旧型の共通セレクトボックス・検索レイヤー部品を使う場合はselectboxが必要です
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->

<!--#INCLUDE FILE="../../../food/tn/common/hacchu_moto_shiiresaki/HacchuMotoShiiresakiSearch.asp"-->		<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../../../food/tn/common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSelect.asp"-->		<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../../../food/tn/common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSelect_js.asp"-->	<%' セレクトボックス用JavaScript %>
<!--#INCLUDE FILE="../../../food/tn/common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSearch.asp"-->		<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../../../food/tn/common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSearch_js.asp"-->	<%' 検索レイヤー用JavaScript %>
<!--#INCLUDE FILE="../../../food/tn/common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSelect.asp"-->		<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../../../food/tn/common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSelect_js.asp"-->	<%' セレクトボックス用JavaScript %>
<!--#INCLUDE FILE="../../../food/tn/common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSearch.asp"-->		<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../../../food/tn/common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSearch_js.asp"-->	<%' 検索レイヤー用JavaScript %>


<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmf710/const.asp"-->
<!--#INCLUDE FILE="../tmf710/default_html.asp"-->
<!--#INCLUDE FILE="../tmf710/default_js.asp"-->
<!--#INCLUDE FILE="../tmf710/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmf710/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmf710/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmf710/meisai_vbs.asp"-->

<%
SESSION("PROCID") = "tmf710"		'値はTXX990のような形式のプログラムID
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If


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
'　|　明細検索画面の処理
'　|
'　|●meisai_ajax_***.asp
'　|　明細表示結果画面、更新処理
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
'　|●program.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
%>
