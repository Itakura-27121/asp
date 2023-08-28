<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.9.28 default.asp -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : オーダーブック作成支援：初期アクセスファイル
'*  備考        : 
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.7.22 V2A9-344 ASPIT管理画面のEdge・Chromeブラウザ対応・No27 by 川上
'*              : Rev 22.9.28  V2A9-402　メニューマスタ画面における削除エラーの改修 by大隈
'*  特記事項    : ★★★★★★★★★★★★★★★★★★★★★
'*              : ★ 次回改修時にexe呼び出し個所を改修し、★
'*              : ★ このコメントを削除する事             ★
'*              : ★★★★★★★★★★★★★★★★★★★★★
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->

<!--#INCLUDE FILE="../tmfe00/const.asp"-->
<!--#INCLUDE FILE="../tmfe00/default_html.asp"-->
<!--#INCLUDE FILE="../tmfe00/default_js.asp"-->
<!--#INCLUDE FILE="../tmfe00/default_vbs.asp"-->

<!--#INCLUDE FILE="../tmfe00/search_html.asp"-->
<!--#INCLUDE FILE="../tmfe00/search_js.asp"-->
<!--#INCLUDE FILE="../tmfe00/search_vbs.asp"-->

<!--#INCLUDE FILE="../tmfe00/guidance_html.asp"-->
<!--#INCLUDE FILE="../tmfe00/guidance_js.asp"-->

<!--#INCLUDE FILE="../tmfe00/menuMeisai_html.asp"-->
<!--#INCLUDE FILE="../tmfe00/menuMeisai_js.asp"-->
<!--#INCLUDE FILE="../tmfe00/menuMeisai_vbs.asp"-->

<!--#INCLUDE FILE="../tmfe00/hacchuBunruiMeisai_html.asp"-->
<!--#INCLUDE FILE="../tmfe00/hacchuBunruiMeisai_js.asp"-->
<!--#INCLUDE FILE="../tmfe00/hacchuBunruiMeisai_vbs.asp"-->
<!--#INCLUDE FILE="../tmfe00/hacchuBunruiMeisaiDetail_layer_js.asp"-->

<!--#INCLUDE FILE="../tmfe00/obPattern_html.asp"-->
<!--#INCLUDE FILE="../tmfe00/obPattern_js.asp"-->
<!--#INCLUDE FILE="../tmfe00/obPattern_vbs.asp"-->
<!--#INCLUDE FILE="../tmfe00/obPatternDetail_layer_ajax_js.asp"-->


<%
SESSION("PROCID") = "TMFE00"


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
'　|●search_***.asp
'　|　初期表示画面の処理
'　|
'　|●guidance_***.asp
'　|　入力ガイダンス表示部の処理
'　|
'　|●menuMeisai_***.asp
'　|　メニュー別明細画面の処理
'　|
'　|●hacchuBunruiMeisai_***.asp
'　|　発注分類明細画面の処理
'　|
'　|●hacchuBunruiMeisai_csvDownload.asp
'　|　発注分類明細画面のCSVダウンロード処理
'　|
'　|●hacchuBunruiMeisaiDetail_layer_***.asp
'　|　オーダーブック反映詳細レイヤ
'　|
'　|●history_layer_***.asp
'　|　オーダーブック作成支援実行履歴
'　|
'　|●obPattern_***.asp
'　|　ＯＢ登録パターン明細画面
'　|
'　|●obPatternDetail_layer _***.asp
'　|　ＯＢ登録パターン設定レイヤ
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