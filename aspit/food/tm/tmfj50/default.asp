<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.4.24 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「メール受信設定マスタ」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 15.5.21  新規作成 by 末永
'*              : Rev 15.9.15  L_ﾒｰﾙFの最終行番号登録を9999→99999に修正 by 末永
'*              : Rev 17.2.8   No.15_031 売上速報機能（メール送信） by 佐藤
'*              : Rev 17.4.17  掲示板メール修正対応 by 力久
'*              : Rev 18.10.18 文言の改善・売上ポータルから利用できるよう修正等 by 末永
'*              : Rev 18.11.9  取引仕入先が設定されていない場合も受信設定できるよう修正 by 末永
'*              : Rev 18.11.12 使用不可文字が取得できない不具合を修正 by 末永
'*              : Rev 19.2.20  店舗セレクトがグレーアウトのまま選択できない不具合を修正(help-3612) by 末永
'*              : Rev 23.4.24  V2A9-488トーホー様買掛システム（1次フェーズ) by 徳永
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfj50/include_default.asp"-->
<%

SESSION("PROCID") = "tmfj50"
If apblnConst_DebugMode Then
    apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    apstrLogName = SESSION("PROCID")
End If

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
'　|●kensakuAjax_copyConfig.asp
'　|　メールアドレス設定レイヤ複写登録処理時のajax処理
'　|
'　|●kensakuAjax_registAddressLayer.asp
'　|　メールアドレス設定レイヤのajax処理
'　|
'　|●kensakuAjax_registConfigLayer.asp
'　|　メール受信設定レイヤのajax処理
'　|
'　|●kensakuAjax_insertAddress.asp
'　|　メールアドレス設定レイヤ登録処理時のajax処理
'　|
'　|●kensakuAjax_insertConfig.asp
'　|　メール受信設定レイヤ登録処理時のajax処理
'　|
'　|●kensakuAjax_uriageMailSetteiLayer.asp
'　|　売上報告メール送信設定レイヤのajax処理
'　|
'　|●kensakuAjax_uriageMailSetteiLayer_outputItem.asp
'　|　出力項目設定レイヤのajax処理
'　|
'　|●kensakuAjax_uriageMailSetteiLayer_searchTenpo.asp
'　|　店舗設定(売上報告メール)レイヤのajax処理
'　|
'　|●kensakuAjax_uriageMailSetteiLayer_update.asp
'　|　売上報告メール送信設定レイヤの更新処理のajax処理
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
