<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 20.8.12 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「物流センター用発注入力」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 15.12.17 新規作成 by 田坂
'*              :              更新対象が複数の発注店舗の食材の場合の更新処理不備を修正 by 高木
'*              : Rev 16.7.20  配送設定(臨時)の設定が効かない場合がある不具合を修正 by 田坂
'*              : Rev 16.7.26  表示区分 = 2(入荷数)の集計誤りを修正 by 吉村
'*              : Rev 16.8.8   臨時の追加配送設定で締時間を過ぎても入力できる不具合を修正 by 高木
'*              : Rev 16.8.25  締済みの発注データが表示されてしまうバグ修正 by 高木
'*              : Rev 19.05.31 No.19_007  イートアンド新受発注対応 by 白水
'*              : Rev 20.8.12  No.156 イートアンド様ホールディングス化に伴う分社化対応（s-1067） by 松尾
'************************************************************************
%>
<!--#INCLUDE FILE="../thf420/include_default.asp"-->
<%
SESSION("PROCID") = "thf420"
If agblnDebugMode Then
    agstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    agstrLogName = SESSION("PROCID")
End If
aplngFcMode = G_CON_FC_MODE_NORMAL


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
'　|●kensakuAjax_registLayer.asp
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
