<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.6.2 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.4.2   新規作成 by 田坂
'*  更新履歴    : Rev 14.7.12  include修正 by 山村
'*              : Rev 15.4.21  No.15_001 カクヤス発注ファイルアップロード対応 by 安田.
'*              : Rev 15.10.5   No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 18.2.15  【保守対応】送信ボタン連打で複数回送信できる不具合を修正(help-2147) by 末永
'*              : Rev 18.7.2  No.18_027 「使用日」項目の追加対応 by 松尾
'*              : Rev 22.6.2   V2A9-385 発注アップロードの送信エラー対応(help-7902) by 横尾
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
<!--#INCLUDE FILE="../thf220/const.asp"-->
<!--#INCLUDE FILE="../thf220/default_html.asp"-->
<!--#INCLUDE FILE="../thf220/default_js.asp"-->
<!--#INCLUDE FILE="../thf220/default_vbs.asp"-->

<!--#INCLUDE FILE="../thf220/meisai_html.asp"-->
<!--#INCLUDE FILE="../thf220/meisai_js.asp"-->
<!--#INCLUDE FILE="../thf220/meisai_vbs.asp"-->

<%
SESSION("PROCID") = "THF220"		'値はTXX990のような形式のプログラムID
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
'　|●preview_ajax.asp
'　|　帳票出力用ワーク作成処理のサンプル
'　|
'　|●pattern_***.asp
'　|　パターン設定画面の処理…ページ遷移の実装サンプル
'　|
'　|●sample_***.asp
'　|　共通部品使用サンプル画面の処理…セレクトボックス・検索レイヤの実装サンプル
'　|
'　|●sample2_***.asp
'　|　共通部品使用サンプル画面の処理…いろいろ実装サンプル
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
