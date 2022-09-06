<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.7.7 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 営業コメント照会・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 15.1.19  新規作成 by 江崎
'*              : Rev 19.2.1   No.17_088 勤怠大改修PJ_2次（s-682） 勤怠2018対応 by 吉村
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900) ドキュメントモード：Edge対応及び、テーブルヘッダ固定 by 吉村
'*              :              ※先々消えゆく画面と言うことを踏まえ、再利用性を無視してfixed_midashi.jsをダイレクト導入
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900) by 松尾み
'*              : Rev 19.3.29  No.18_057 BeBloom要望対応(s-900) 「スクロール用アイコン」対応 by 吉村
'*              : Rev 22.4.4  No.355 【保守対応】営業コメント照会で表示店舗がおかしい不具合(help-7651) by 松尾
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 中間
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 村山
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb40/include_default.asp"-->
<%
SESSION("PROCID") = "tafb40"
If apblnConst_DebugMode Then
    apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_NORMAL


Call asInitialize_Default()


'ファイル説明（画面依存）
'　================================================================
'　|
'　|●kensaku_***.asp
'　|　検索画面の処理
'　|
'　|●kensakuLoad_meisai_itiran.asp
'　|　明細検索処理時のajax処理(検索内容で「状況一覧」選択時)
'　|
'　|●kensakuLoad_meisai_jisseki.asp
'　|　明細検索処理時のajax処理(検索内容で「実績項目集計」選択時)
'　|
'　|●kensakuLoad_meisai_comment_itiran.asp
'　|　明細検索処理時のajax処理(検索内容で「コメント一覧」選択時)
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
