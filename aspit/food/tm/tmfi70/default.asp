<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.1.19 default.asp -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル
'*  備考        : 
'*  更新履歴    : Rev 13.6.12 新規作成 by 江崎
'*  　　　　    : Rev 22.1.19 No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 井上
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->

<!--#INCLUDE FILE="../tmfi70/tenpo/TenpoSearch.asp"-->						<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../tmfi70/tenpo/TenpoSearch_js.asp"-->					<%' 店舗検索レイヤー(JavaScript)%>

<!--#INCLUDE FILE="../tmfi70/const.asp"-->
<!--#INCLUDE FILE="../tmfi70/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmfi70/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmfi70/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tmfi70/default_html.asp"-->
<!--#INCLUDE FILE="../tmfi70/default_js.asp"-->
<!--#INCLUDE FILE="../tmfi70/default_vbs.asp"-->

<%
SESSION("PROCID") = "TMFI70"
apstrLogName		= SESSION("PROCID")



Call asInitialize_Default()


'フォルダ説明
'　================================================================
'　|
'　|●bumon
'　|　このプログラムでのみ利用する部門セレクトボックス用の関数群を配置する。
'　|
'　|●shokuzai_chu_bunrui_layer
'　|　このプログラムでのみ利用する中分類セレクトボックス用の関数群を配置する。
'　|
'　|●tenpo
'　|　このプログラムでのみ利用する店舗検索ウィンドウ用の関数群を配置する。
'　|
'　|●tenpo_layer
'　|　このプログラムでのみ利用する店舗セレクトボックス用の関数群を配置する。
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
'　|　各種定数を宣言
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