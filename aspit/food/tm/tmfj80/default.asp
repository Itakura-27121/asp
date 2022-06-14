<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.6.14 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 外部FTPサーバ送受信設定・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 15.1.28  新規作成 by 田中
'*              : Rev 16.9.12  仕入実績DLの定期出力にてエラーとなるバグ対応 by 高木
'*              : Rev 22.6.14　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj80/include_default.asp"-->
<%
'下の"tmfj80"にプログラムIDを設定後、このコメントを消してください'
SESSION("PROCID") = "tmfj80"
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
'ファイル説明（画面依存）
'　================================================================
'　|
'　|●kensakuLoad_meisai.asp
'　|　明細検索処理時のajax処理
'　|
'　|●kensakuAjax_insert.asp
'　|　登録処理時のajax処理
'　|
'　|●kensakuAjax_delete.asp
'　|　削除処理時のajax処理
'　|
'　================================================================
'
'
'ファイル説明（画面非依存）
'　================================================================
'　|
'　|●default.asp
'　|　初期呼び出しファイル
'　|
'　|●default.css
'　|　プログラム固有CSSファイル
'　|
'　|●default.js
'　|　プログラム固有JSファイル
'　|
'　|●default_const.asp
'　|　定数定義ファイル
'　|
'　|●default_dim.asp
'　|　変数定義ファイル
'　|
'　|●default_dispatcher.asp
'　|　振り分け処理ASP
'　|
'　|●default_framework.asp
'　|　フレームワーク処理ASP。原則編集禁止
'　|
'　|●default_vbsfunction.asp
'　|　VBScript関数定義ファイル
'　|
'　|●include_ajax.asp
'　|　ajax呼び出し受付asp用の一括INCLUDEファイル
'　|
'　|●include_default.asp
'　|　default.aspのための一括INCLUDEファイル
'　|
'　================================================================
%>
