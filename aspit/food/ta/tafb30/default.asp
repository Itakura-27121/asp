<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.3.9 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「営業コメント入力」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 15.1.20  新規作成 by 安田
'*              : Rev 17.9.5 【保守対応】(20170810 返品伝票加算調査)返品伝票が加算されてしまうバグを修正 by 藤本
'*              : Rev 19.1.9  No.18_057  Be BLOOM様開発案件(s-900) by 松尾み
'*              : Rev 23.3.9  V2A9-419 iOS16・Android12対応(s-1161)ランクAB_No.28  by 川上
'************************************************************************
%>
<!--#INCLUDE FILE="../tafb30/include_default.asp"-->
<%
SESSION("PROCID") = "TAFB30"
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
'　|●kensakuLoad_meisai_uriagemeisai.asp
'　|　売上明細再取得処理時(マスタ内容に反映ボタン押下時)のajax処理
'　|
'　|●kensakuLoad_meisai_uriagemeisai_jiseki.asp
'　|　売上明細・売上実績再取得処理時(最新実績反映ボタン押下時)のajax処理
'　|
'　|●kensakuLoad_meisai_commentinfo.asp
'　|　コメント情報部再取得処理時のajax処理
'　|
'　|●kensakuAjax_registLayer.asp
'　|　回答者指定レイヤ関係処理時のajax処理
'　|
'　|●kensakuAjax_update.asp
'　|　明細更新処理時のajax処理
'　|
'　|●kensakuAjax_update_portalcomment.asp
'　|　ポータルコメント更新処理時のajax処理
'　|
'　|●kensakuAjax_update_uriagecomment.asp
'　|　売上コメント更新処理時のajax処理
'　|
'　|●kensakuAjax_insert_kaitoshashitei_comment.asp
'　|　回答者指定コメント登録処理時のajax処理
'　|
'　|●kensakuAjax_insert_comment.asp.asp
'　|　コメント入力登録処理時のajax処理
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
