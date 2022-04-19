<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.4.18 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「機能名」・営業日報設定マスタ
'*  備考        : 各ソース内「カテゴリ設定画面」とは「見出し設定画面」の旧称
'*              : 変数名、ファイル名、DB名等に「カテゴリ（category）」の名前で
'*              : 残存しているため留意すること
'*              : ・2015/03/24、タイトル変更要望あり全画面のメインタイトルが
'*              : 　「営業日報マスタ」から「営業コメント入力設定マスタ」へ変更
'*              : 　ソース内は実際の画面表示のみ対応とし、コメント修正は行わない
'*  更新履歴    : Rev 15.01.27 新規作成 by 八太
'*              : Rev 21.12.24 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'*              : Rev 22.4.18 No.362 営業コメント入力設定マスタ明細増対応（help-7651） by 川上
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj90/include_default.asp"-->
<%
SESSION("PROCID") = "TMFJ90"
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
'　|●kensaku_***.asp
'　|　検索画面の処理
'　|
'　|●kensakuLoad_meisai.asp
'　|　明細検索処理時のajax処理
'　|
'　|●kensakuLoad_registLayer.asp
'　|　新規登録レイヤのajax処理
'　|
'　|●kensakuAjax_update.asp
'　|　明細更新処理時のajax処理
'　|
'　|●kensakuAjax_insert.asp
'　|　登録処理時のajax処理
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
