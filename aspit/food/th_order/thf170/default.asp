<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.3.10 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「マルチ発注入力」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14. 5.14 新規作成 by安田
'*              : Rev 14. 9.9  商品情報表示レイヤの共通処理化 by 末永
'*              : Rev 14.10.15 IE9のバグ対策 by 田坂
'*              : Rev 14.10.22 MonitorLog出力 by 西野
'*              : Rev 15.4.10  FC店舗ログイン時に大分類が正しく表示されない不具合対応 by tamura
'*              : Rev 16.1.7   発注日指定検索時に変数未定義エラーとなる不具合対応 by 森川
'*              : Rev 16.6.14  No.16_007 ホンダ開発 by 力久
'*              : Rev 18.4.2  【保守対応】商品情報レイヤの摘要文言テキストボックスでEnter押下時のエラー対応 by 末永
'*              : Rev 21.8.16  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'*              : Rev 21.12.1  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No22&23 by 吉村
'*              : Rev 22.6.6   V2A9-388 マルチ発注入力の発注分類表示について（help-7521） by 松尾
'*              : Rev 25.1.8   help-13056 「マルチ発注入力」の画面崩れ確認依頼 by吉村
'*              : Rev 25.3.10  V2A9-1201 不正発注データの制御の件 (s-1409) by 吉村
'************************************************************************
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
' ⇒共通セレクトボックス・検索レイヤーを使用しない場合、selectbox_paramを削除してください
' ⇒旧型の共通セレクトボックス・検索レイヤー部品を使う場合はselectboxが必要です
%>
<%'共通部分%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_order.asp"-->

<%'INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"内容%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->											<%' 企業 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->										<%' 企業(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->											<%' 店舗 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->										<%' 店舗(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->											<%' 部門 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->										<%' 部門(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect.asp"-->	<%' 仕入先配送パターン %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"--><%' 仕入先配送パターン(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect.asp"-->				<%' 業態発注分類 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_gyotai/HacchuBunruiGyotaiSelect_js.asp"-->			<%' 業態発注分類(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect.asp"-->				<%' 店舗発注分類 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_tenpo/HacchuBunruiTenpoSelect_js.asp"-->			<%' 店舗発注分類(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_hacchu/HacchuBunruiHacchu.asp"-->					<%' 発注関連発注分類 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/hacchu_bunrui_hacchu/HacchuBunruiHacchu_js.asp"-->				<%' 発注関連発注分類(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->										<%' 科目 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->									<%' 科目(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->				<%' 食材大分類 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->			<%' 食材大分類(JavaScript) %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->				<%' 食材中分類 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->			<%' 食材中分類(JavaScript) %>
<%'■検索レイヤー用 ※二番目のレイヤーは引数対応 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->											<%' 店舗 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->										<%' 店舗(JavaScript) %>
<%'■特殊条件のセレクトボックス・検索レイヤー用（特殊条件用） ※上記の共通セレクトとは大きく条件が異なる場合に作成 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/include.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/layer/safetyfoodinfo/include.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../thf170/const.asp"-->
<!--#INCLUDE FILE="../thf170/default_html.asp"-->
<!--#INCLUDE FILE="../thf170/default_js.asp"-->
<!--#INCLUDE FILE="../thf170/default_vbs.asp"-->

<!--#INCLUDE FILE="../thf170/meisai_html.asp"-->
<!--#INCLUDE FILE="../thf170/meisai_js.asp"-->
<!--#INCLUDE FILE="../thf170/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../thf170/UserActionLog.asp"-->
<%
SESSION("PROCID") = "THF170"		'値はTXX990のような形式のプログラムID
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
