<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.3.20 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13.10.2 新規作成 by 内田
'*              : Rev 14.7.14 不要include見直し by yamamura
'*              : Rev 14.8.26 部門セレクタの初期値を未選択に変更 by 末永
'*              : Rev 15.1.30 検索条件の追加(廃棄一覧からの遷移時) by 末永
'*              : Rev 15.8.31 業態メニュー運用処理バグ修正 by tamura
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 15.9.16 発注分類不具合対応および共通化対応 by 末永
'*              : Rev 15.11.30  共通セレクト項目（店舗・部門）が空の場合、エラーとなるように対応 by 森川
'*              : Rev 16.01.29 No.15_021 生産管理(ベーカリー店舗内向け) by 佐藤
'*              : Rev 16.5.24  No.15_021 生産管理(ベーカリー店舗内向け) 2次ﾌｪｰｽﾞ by 高木
'*              : Rev 19.10.25  No.19_035  ios12,android9対応(s-978) by 小川
'*              : Rev 21.1.22  No.181 在庫締と在庫操作のタイミング重複時の不正データ生成回避対応（s-1078） by 鈴木
'*              : Rev 21.6.14  No.254 【保守対応】廃棄入力の検索時間（help-6798） by 鈴木
'*              : Rev 21.6.29 【保守対応】No.259 ロス管理対象外半製品の廃棄でレシピ展開されない不具合(help-6808) by 松尾
'*              : Rev 21.10.27 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID削除 AspitID追加 by 横尾
'*              : Rev 21.12.23 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.2.2   No.262 廃棄入力、レシピメニューマスタ画面で不使用食材・半製品を非表示にしたい（s-1123） by 鈴木
'*              : Rev 22.9.16  【保守対応】V2A9-434 廃棄入力でメニュー部門を指定すると出てこないメニューがある件（help-8398） by 松尾
'*              : Rev 23.2.20   V2A9-104 食材マスタ自動削除プログラム構築 削除予定食材を非表示とする by 川上
'*              : Rev 23.3.20 V2A9-419 iOS16-Android12対応(s-1161) by 鷺山
'************************************************************************
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
' ⇒共通セレクトボックス・検索レイヤーを使用しない場合、selectbox_paramを削除してください
' ⇒旧型の共通セレクトボックス・検索レイヤー部品を使う場合はselectboxが必要です
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_group/MenuGroupSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bumon/MenuBumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/menu_bunrui/MenuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_special/hacchu_bunrui_tg/HacchuBunrui_tg_Select_js.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tgf450/const.asp"-->
<!--#INCLUDE FILE="../tgf450/default_html.asp"-->
<!--#INCLUDE FILE="../tgf450/default_js.asp"-->
<!--#INCLUDE FILE="../tgf450/default_vbs.asp"-->

<!--#INCLUDE FILE="../tgf450/meisai_html.asp"-->
<!--#INCLUDE FILE="../tgf450/meisai_js.asp"-->
<!--#INCLUDE FILE="../tgf450/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../../tm/tmf310/recipe_ajax_search_js.asp"-->


<%
SESSION("PROCID") = "tgf450"		'値はTXX990のような形式のプログラムID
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
'　|●meisai_***.asp
'　|　明細検索、表示画面の処理
'　|
'　|●pattern_***.asp
'　|　パターン設定画面の処理…ページ遷移の実装サンプル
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
