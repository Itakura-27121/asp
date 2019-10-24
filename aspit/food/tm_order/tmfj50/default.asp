<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev YY.M.D default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「仕入先メール受信設定マスタ」・初期アクセスファイル(仕入先ログイン)
'*  備考        : 
'*  更新履歴    : Rev YY.M.D 新規作成 by----
'************************************************************************
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
' ⇒共通セレクトボックス・検索レイヤーを使用しない場合、selectbox_paramを削除してください
' ⇒旧型の共通セレクトボックス・検索レイヤー部品を使う場合はselectboxが必要です
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->
<!--#INCLUDE FILE="../../../food/tn/common/include.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tmfj50/const.asp"-->
<!--#INCLUDE FILE="../tmfj50/default_html.asp"-->
<!--#INCLUDE FILE="../tmfj50/default_js.asp"-->
<!--#INCLUDE FILE="../tmfj50/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmfj50/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmfj50/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmfj50/meisai_vbs.asp"-->

<!--#INCLUDE FILE="../tmfj50/pattern_html.asp"-->
<!--#INCLUDE FILE="../tmfj50/pattern_js.asp"-->
<!--#INCLUDE FILE="../tmfj50/pattern_vbs.asp"-->

<!--#INCLUDE FILE="../tmfj50/sample_html.asp"-->
<!--#INCLUDE FILE="../tmfj50/sample_js.asp"-->
<!--#INCLUDE FILE="../tmfj50/sample_vbs.asp"-->

<!--#INCLUDE FILE="../tmfj50/sample2_html.asp"-->
<!--#INCLUDE FILE="../tmfj50/sample2_js.asp"-->
<!--#INCLUDE FILE="../tmfj50/sample2_vbs.asp"-->

<!--#INCLUDE FILE="../tmfj50/kokubu_html.asp"-->
<!--#INCLUDE FILE="../tmfj50/kokubu_js.asp"-->
<!--#INCLUDE FILE="../tmfj50/kokubu_vbs.asp"-->


<%
SESSION("PROCID") = "TMFJ50"		'値はTXX990のような形式のプログラムID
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
'　|●kokubu_***.asp
'　|　仕入先発注用共通部品使用サンプル画面の処理…セレクトボックス・検索レイヤの実装サンプル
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
