<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.5.11 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「機能名」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 16.5.20  新規作成 by 力久
'*              : Rev 17.3.1   No.16_090 発注書兼納品書　項目追加 by 藤本
'*              : Rev 17.3.16  共通セレクトボックスのリスト表示に必要な、営業所CDのhidden値を設定 by 末永
'*              : Rev 17.5.25  備考登録内容によりキー違反になる不具合対応 by 力久
'*              : Rev 17.10.20 【保守対応】複数の発注者が存在する場合の伝票不具合修正（help-1711） by 力久
'*			    : Rev 19.7.9    軽減税率対応(s-57)のため処理を追加 by 小川
'*			    : Rev 23.5.11 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*			    : Rev 25.3.7  V2A9-1092 トーホー様買掛案件の追加対応（3次）（s-1353）by メーダーヴィ
'************************************************************************
%>
<!--#INCLUDE FILE="../tjr340/include_default.asp"-->
<%
'下の"tjr340"にプログラムIDを設定後、このコメントを消してください'
SESSION("PROCID") = "tjr340"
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
'　|●kensakuAjax_registLayer.asp
'　|　新規登録レイヤのajax処理
'　|
'　|●kensakuAjax_update.asp
'　|　明細更新処理時のajax処理
'　|
'　|●kensakuAjax_insert.asp
'　|　登録処理時のajax処理
'　|
'　|●kensakuAjax_preview.asp
'　|　帳票出力処理時のajax処理
'　|
'　|●pop_pdf.asp
'　|　PDF画面を表示
'　|
'　|●kensakuAjax_sample.asp
'　|　サンプルコード片のファイル(Exe実行/ダウンロード)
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
