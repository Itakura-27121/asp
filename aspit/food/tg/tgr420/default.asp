<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.4.13 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「棚卸分析比較表」・初期アクセスファイル(通常ログイン)
'*  備考        : 【アメイズ専用】(※標準版はtgr470)
'*  更新履歴    : Rev 13.7.4   新規作成 by 佐藤
'*              : Rev 13.10.11 棚卸未入力の場合、単価に未入力と表示 by 田坂
'*              : Rev 14.7.2   No.13_023 アメイズ発注支援再構築・対応  by 吉村
'*              : Rev 14.10.20 ログインユーザーがアメイズの場合、月別総平均単価の計算方法をアメイズ仕様に変更 by 佐藤
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 21.12.27 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.2.21  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 23.4.13 V2A9-419 iOS16-Android12対応(s-1161) by メーダーヴィ
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/daibunrui/DaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/daibunrui/DaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/chubunrui/ChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/chubunrui/ChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->

<!--#INCLUDE FILE="../tgr420/const.asp"-->
<!--#INCLUDE FILE="../tgr420/default_html.asp"-->
<!--#INCLUDE FILE="../tgr420/default_js.asp"-->
<!--#INCLUDE FILE="../tgr420/default_vbs.asp"-->

<!--#INCLUDE FILE="../tgr420/meisai_html.asp"-->
<!--#INCLUDE FILE="../tgr420/meisai_js.asp"-->
<!--#INCLUDE FILE="../tgr420/meisai_vbs.asp"-->


<%
SESSION("PROCID") = "TGR420"
If apblnConst_DebugMode Then
	apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_NORMAL


Call asInitialize_Default()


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
'　|●pop_pdf.asp
'　|　帳票出力ポップアップ画面
'　|
'　|●program.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
%>
