<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.3.2 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 13.10.25 新規作成 by 安田
'*  更新履歴    : Rev 14.07.15 include修正 by山村
'*              : Rev 15.01.15 発注支援 新受発注対応 by 藤本
'*              : Rev 15.05.08 No.15_001 カクヤス対応 by 安田
'*              : Rev 15.06.08 No.15_014 全部門発注タブレット対応 by 安田
'*              : Rev 16.05.12 No.16_007 ホンダ開発対応 by 佐藤
'*              : Rev 16.7.21  No.16_026 レスポンス対応（前週実績）by 藤本
'*              : Rev 18.2.22  No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 21.8.27  No.261 発注支援機能の強化（s-1122）By 川上
'*              : Rev 21.12.21 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'*              : Rev 23.3.2   V2A9-447 発注支援システムにおける発注入力自動更新機能（s-1204） by 吉村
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

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfj20/const.asp"-->
<!--#INCLUDE FILE="../tmfj20/default_html.asp"-->
<!--#INCLUDE FILE="../tmfj20/default_js.asp"-->
<!--#INCLUDE FILE="../tmfj20/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmfj20/kihon_html.asp"-->
<!--#INCLUDE FILE="../tmfj20/kihon_js.asp"-->
<!--#INCLUDE FILE="../tmfj20/kihon_vbs.asp"-->

<!--#INCLUDE FILE="../tmfj20/hatyu_html.asp"-->
<!--#INCLUDE FILE="../tmfj20/hatyu_js.asp"-->
<!--#INCLUDE FILE="../tmfj20/hatyu_vbs.asp"-->

<!--#INCLUDE FILE="../tmfj20/syukanhatyu_html.asp"-->
<!--#INCLUDE FILE="../tmfj20/syukanhatyu_js.asp"-->
<!--#INCLUDE FILE="../tmfj20/syukanhatyu_vbs.asp"-->


<%
SESSION("PROCID") = "tmfj20" 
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
'　|●kihon_***.asp
'　|　発注基本設定画面の処理
'　|
'　|●hatyu_***.asp
'　|　発注入力項目制御設定画面の処理
'　|
'　|●syukanhatyu_***.asp
'　|　週間発注入力項目制御設定画面の処理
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
