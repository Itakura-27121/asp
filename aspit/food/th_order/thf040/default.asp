<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.12.9 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「本部発注入力」・初期アクセスファイル(通常ログイン)
'*  備考        : 単体テスト未実施だったためRev 15.1.28を破棄し、
'*              : テンプレートを入れ替えてRev 16.4.6で再作成
'*  更新履歴    : Rev 14.6.11  新規作成 by安田
'*              : Rev 14.9.9   商品情報表示レイヤの共通処理化 by 末永
'*              : Rev 15.1.28  [M_大分類]が削除された食材は取得しないように変更等 By 森川
'*              : Rev 16.4.6   No.16_013 本部発注入力 新受発注対応 新規作成 by 吉村
'*              : Rev 20.3.5   No.87 小数発注制御の改修（s-1043） By 西野
'*              : Rev 21.8.11  No.253 接続APサーバー切替り対応_ASP発注入力 SESSIONID削除 AspitID追加 by 横尾
'*              : Rev 21.12.9  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../thf040/include_default.asp"-->
<%
SESSION("PROCID") = "THF040"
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
'　|●kensakuLoad_update.asp
'　|　明細更新処理時のajax処理
'　|
'　|●kensakuAjax_searchShokuzai.asp
'　|　食材コード検索処理のajax処理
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
