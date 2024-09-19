<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 24.9.5 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「期間シフト表」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 14.10.3  新規作成 by 安田
'*              : Rev 15.1.15  No.14_003 勤怠シフト改修５次 24hシフトの時間帯判定バグ対応 by 吉村
'*  　　　　    : Rev 15.8.11  No.15_035 店舗ごと部署作成・60進法表示対応 by 江崎
'*            　: Rev 15.8.31 自動チェックツールの判定箇所を修正 by 力久
'*              : Rev 15.9.17  №15_035 店舗ごとに部署作成・時間表記対応 追加修正 by 藤本
'*              : Rev 15.10.6  部署管理単位が１つ以上店舗単位管理の場合、従業員検索の部署セレクトが店舗連動するように修正 by 西野
'*              : Rev 16.4.1  No.15_069 個人情報アクセスログ取得 アクセスログの出力を追加 by 力久
'*              : Rev 21.7.9  No.230 シフト管理表示用社員CD使用可能対応（s-1101） by 川上
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 24.9.5   V2A9-1121 help-12327 期間シフト入力のカウントがどのように計算されているのか by 吉村
'************************************************************************
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->			<% 'SVF帳票操作クラスファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	<% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"--><% 'VBScript標準関数ファイル（帳票用機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	<% 'VBScript標準関数ファイル（任意追加機能） %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/busho/BushoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/jugyoin/JugyoinSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->

<%'個別機能INCLUDE'%>
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../ter220/const.asp"-->
<!--#INCLUDE FILE="../ter220/default_html.asp"-->
<!--#INCLUDE FILE="../ter220/default_js.asp"-->
<!--#INCLUDE FILE="../ter220/default_vbs.asp"-->

<!--#INCLUDE FILE="../ter220/meisai_html.asp"-->
<!--#INCLUDE FILE="../ter220/meisai_js.asp"-->
<!--#INCLUDE FILE="../ter220/meisai_vbs.asp"-->

<%
SESSION("PROCID") = "ter220"		'値はTXX990のような形式のプログラムID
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
