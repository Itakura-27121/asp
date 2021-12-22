<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.12.22 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「研修者一覧」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.9.4   新規作成 by安田
'*              : Rev 15.10.5  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 吉村
'*              : Rev 16.3.31  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 18.8.23 【保守対応】研修完了日を正しく取得出来ない場合がある不具合を修正（help-2895） by 末永
'*              : Rev 21.12.22 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114） by 吉村
'************************************************************************
' ⇒INCLUDEは最小限になるように減らしてください。
' ⇒PCでしか使用しない機能の場合、vbs_multidevice.aspを削除してください
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->			<% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"--><% 'VBScript標準関数ファイル（帳票用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	<% 'VBScript標準関数ファイル（任意追加機能） %>

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<%'従業員%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch_js.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tbr310/const.asp"-->
<!--#INCLUDE FILE="../tbr310/default_html.asp"-->
<!--#INCLUDE FILE="../tbr310/default_js.asp"-->
<!--#INCLUDE FILE="../tbr310/default_vbs.asp"-->

<!--#INCLUDE FILE="../tbr310/meisai_html.asp"-->
<!--#INCLUDE FILE="../tbr310/meisai_js.asp"-->
<!--#INCLUDE FILE="../tbr310/meisai_vbs.asp"-->



<%
SESSION("PROCID") = "tbr310"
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
'　|●common_ajax.asp
'　|　明細検索・確認・帳票出力共通の処理
'　|
'　|●preview_ajax.asp
'　|　帳票出力用ワーク作成処理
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
