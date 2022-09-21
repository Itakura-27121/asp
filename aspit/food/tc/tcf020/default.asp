<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.7.7 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「生産実績入力」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 16.1.20  No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.5.24  追加対応（Enter遷移追加・レイアウトの一部修正） by 吉村
'*              : Rev 16.7.11  追加対応（生産管理対象外でも計画入力有りのメニューは入力可とする） by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21&23 by 吉村
'*              : Rev 22.1.17  No.268 生産計画発注リスト出力条件の追加 by 鈴木
'*          　  : Rev 22.7.7   V2A9-301 iOS15・iPadOS15対応(s-1139) by 中間
'*              : Rev 22.7.7   V2A9-301 iOS15・iPadOS15対応(s-1139) 追加分 by 村山
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf020/include_default.asp"-->
<%
SESSION("PROCID") = "tcf020"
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
'　|●kensakuAjax_update.asp
'　|　明細更新処理時のajax処理
'　|
'　|●meisai_ajax_sync.asp
'　|　明細画面情報をワークDB反映する処理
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
