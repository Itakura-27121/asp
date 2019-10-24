<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 18.9.26 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13. 2. 1 新規作成 by 安田
'*              : Rev 15.10.14 No.15_055 伝票制御の区分追加 by 末永
'*              : Rev 16.2.22  No.15_015 食材ステータス管理 画面遷移制御追加 by 末永
'*              : Rev 16.6.2   No.16_007 ホンダ開発(#208) by 藤本
'*              : Rev.17.4.4   No.16_074 取引設定マスタの改修および仕入先モジュールへの標準表示(s-554)  by 力久
'*              : Rev.17.9.25  No.17_040 No.17_040　内部エラー修正  by 松尾
'*              : Rev.17.12.4  No.17_078 食材検索クエリの参照先テーブル変更 by 矢俣
'*              : Rev 18.3.15 【保守対応】科目セレクトボックスの読込失敗時、確定できないよう制御を追加（help-2212） by 末永
'*              : Rev 18.4.12 【保守対応】ソフメリ利用かつ新規登録伝票時に端数処理区分を取っていない不具合を修正（help-2397） by 末永
'*              : Rev.18.4.26  サーバー移行によるタイムアウトエラー改善 by 末永
'*              : Rev.18.6.15  No.18_029  【ウオクニ様対応含む】使用日対応(s-856)対応 by 石川
'*              : Rev 18.9.11 【保守対応】部門セレクトボックスの読込失敗時、確定できないよう制御を追加（help-3091） by tamura
'*  		    : Rev 18.9.26  No.18_049 タイムアウト・内部エラー改善(s-894) by 松尾み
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
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kamoku/KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<!--#INCLUDE FILE="../tsf050/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../tsf050/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../tsf050/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../tsf050/shiiresaki/ShiiresakiSearch_js.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf050/const.asp"-->
<!--#INCLUDE FILE="../tsf050/default_html.asp"-->
<!--#INCLUDE FILE="../tsf050/default_js.asp"-->
<!--#INCLUDE FILE="../tsf050/default_vbs.asp"-->

<!--#INCLUDE FILE="../tsf050/meisai_html.asp"-->
<!--#INCLUDE FILE="../tsf050/meisai_js.asp"-->
<!--#INCLUDE FILE="../tsf050/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tsf050/meisai_html_tablet.asp"-->
<!--#INCLUDE FILE="../tsf050/meisai_html_smartphone.asp"-->

<!--#INCLUDE FILE="../tsf050/kensaku_js.asp"-->
<!--#INCLUDE FILE="../tsf050/kensaku_tablet_smartphone.asp"-->

<%
SESSION("PROCID") = "tsf050"		'値はTXX990のような形式のプログラムID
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
'　|　表示画面の処理
'　|
'　|●kensaku_***.asp
'　|　食材検索画面(ﾚｲﾔｰ)の処理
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
