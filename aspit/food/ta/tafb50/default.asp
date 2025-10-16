<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.9.17 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「取消レシート照会」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 16.2.4 新規作成 by 力久
'*              : Rev 19.8.23  No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'*              : Rev 20.3.3   No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031）by 藤本
'*              : Rev 21.11.18 No.215 スマレジとの売上連携対応（s-1091） by 鈴木
'*              : Rev 22.6.22  V2A9-392【保守対応】取消レシート照会で検索実行時エラーとなる不具合（help-7690） by 大隈
'*              : Rev 23.4.11  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 25.9.17  V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb50/include_default.asp"-->
<%
SESSION("PROCID") = "tafb50"
If agblnDebugMode Then
    agstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    agstrLogName = SESSION("PROCID")
End If
aplngFcMode = G_CON_FC_MODE_NORMAL


Call asInitialize_Default()


'ファイル説明（画面依存）
'　================================================================
'　|
'　|●kensaku_***.asp
'　|　検索画面の処理
'　|
'　|●kensakuLoad_meisai.asp
'　|　明細検索処理時のajax処理
'　|
'　|●meisaiAjax_registLayer.asp
'　|　ﾚｼｰﾄ詳細レイヤのajax処理
'　|
'　|●meisaiAjax_update.asp
'　|　理由明細更新処理時のajax処理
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
