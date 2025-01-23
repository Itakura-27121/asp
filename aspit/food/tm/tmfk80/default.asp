<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.1.22 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「調理工程表レイアウト登録」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.11.24 No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 松尾
'*              : Rev 23.5.23  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 25.1.22  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk80/include_default.asp"-->
<%
SESSION("PROCID") = "tmfk80"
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
'　|●kensakuAjax_requestPreview.asp
'　|　プレビュー要求のajax処理
'　|
'　|●kensakuAjax_startEditing.asp
'　|　編集開始時のajax処理
'　|
'　|●kensakuAjax_update.asp
'　|　更新ボタン押下時のajax処理
'　|
'　|●kensakuAjax_verifyDuplication.asp
'　|　レイアウト名重複チェックのajax処理
'　|
'　|●kensakuLoad_meisai.asp
'　|　一覧表示時のajax処理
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
