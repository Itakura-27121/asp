<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.7.7 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(仕入先ログイン)
'*  備考        : 
'*  更新履歴    : Rev14.4.18 新規作成 by 森川
'*              : Rev 17.1.6 [No.16_073] 国分直送システム利用部署追加対応 by 江崎
'*              : Rev 21.7.7 No.158 仕入先間発注の利用エリア拡大対応（s-889） by 鈴木
'************************************************************************
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
' ⇒共通セレクトボックス・検索レイヤーを使用しない場合、selectbox_paramを削除してください
' ⇒旧型の共通セレクトボックス・検索レイヤー部品を使う場合はselectboxが必要です
%>
<%'■共通部品 %>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->

<%'■中帳合検索 %>
<!--#INCLUDE FILE="../common/hacchu_moto_shiiresaki/HacchuMotoShiiresakiSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/hacchu_moto_shiiresaki/HacchuMotoShiiresakiSelect_js.asp"-->		<%' セレクトボックス用JavaScript %>
<!--#INCLUDE FILE="../common/hacchu_moto_shiiresaki/HacchuMotoShiiresakiSearch.asp"-->			<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../common/hacchu_moto_shiiresaki/HacchuMotoShiiresakiSearch_js.asp"-->		<%' 検索レイヤー用JavaScript %>
<%'■企業検索 %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSelect.asp"-->		<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSelect_js.asp"-->		<%' セレクトボックス用JavaScript %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSearch.asp"-->		<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_kigyo/ShiiresakiHacchuKigyoSearch_js.asp"-->		<%' 検索レイヤー用JavaScript %>
<%'■店舗検索 %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSelect.asp"-->		<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSelect_js.asp"-->		<%' セレクトボックス用JavaScript %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSearch.asp"-->		<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_tenpo/ShiiresakiHacchuTenpoSearch_js.asp"-->		<%' 検索レイヤー用JavaScript %>
<%'■食材検索 %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiText_js.asp"-->		<%' テキスト検索用JavaScript %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiSearch.asp"-->		<%' 検索レイヤー用HTML %>
<!--#INCLUDE FILE="../common/shiiresaki_hacchu_shokuzai/ShiiresakiHacchuShokuzaiSearch_js.asp"-->	<%' 検索レイヤー用JavaScript %>
<%'--業者大分類セレクト %>
<!--#INCLUDE FILE="../common/gyosha_dai_bunrui/GyoshaDaiBunruiSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/gyosha_dai_bunrui/GyoshaDaiBunruiSelect_js.asp"-->			<%' セレクトボックス用JavaScript %>
<%'--業者中分類セレクト %>
<!--#INCLUDE FILE="../common/gyosha_chu_bunrui/GyoshaChuBunruiSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/gyosha_chu_bunrui/GyoshaChuBunruiSelect_js.asp"-->			<%' セレクトボックス用JavaScript %>
<%'--業者小分類セレクト %>
<!--#INCLUDE FILE="../common/gyosha_sho_bunrui/GyoshaShoBunruiSelect.asp"-->			<%' セレクトボックス用関数 %>
<!--#INCLUDE FILE="../common/gyosha_sho_bunrui/GyoshaShoBunruiSelect_js.asp"-->			<%' セレクトボックス用JavaScript %>

<%'■TNF050 %>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tnf050/const.asp"-->
<!--#INCLUDE FILE="../tnf050/default_html.asp"-->
<!--#INCLUDE FILE="../tnf050/default_js.asp"-->
<!--#INCLUDE FILE="../tnf050/default_vbs.asp"-->

<!--#INCLUDE FILE="../tnf050/meisai_html.asp"-->
<!--#INCLUDE FILE="../tnf050/meisai_js.asp"-->
<!--#INCLUDE FILE="../tnf050/meisai_vbs.asp"-->


<%
SESSION("PROCID") = "TNF050"		'値はTXX990のような形式のプログラムID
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
'　|　明細検索、表示画面の処理
'　|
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
