<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 19.9.6 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「棚卸記入表」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 15.2.27 新規作成 by 田中
'*              : Rev 15.6.30 プレビュー時のタイムアウトエラー対応 by tamura
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*              : Rev 16.1.21 部門マスタ存在しない企業(棚卸実施区分が部門単位)の場合、発注分類未設定食材の表示条件が有効とならない不具合対応 by tamura
'*      		: Rev 16.2.3  レスポンス対策(WITH NOLOCKヒント追加) by 田坂
'*      		:             半製品抽出条件を修正 by 鈴木
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'*              : Rev 16.3.14  No.15_085 棚卸記入表項目追加 By 力久
'*              : Rev 16.6.7  No.16_007 ホンダ開発 By 力久
'*              : Rev 17.7.3  No.17_015 【タイムアウト・内部エラー改善⑩】棚卸記入表(s-667) By 藤本
'*              : Rev 17.8.22  【保守対応】タイムアウト対応 (インデックス指定変更 PK_G_在庫履歴F ⇒ ID_S_G_在庫履歴F) by tamura
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 19.9.6  No.19_023  棚卸記入表が出力できない条件の改善(s-917) by 土井
'*              : Rev 24.2.5  V2A9-879 棚卸記入表の仕様改修（s-1274） by 鶴丸
'************************************************************************
%>
<!--#INCLUDE FILE="../tgr190/include_default.asp"-->
<%
SESSION("PROCID") = "tgr190"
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
'　|●kensakuAjax_preview.asp
'　|　プレビュー処理時のajax処理
'　|
'　|●kensakuAjax_redisplay.asp
'　|　FCｼﾞｰｻﾞｰSVR画面表示制御処理時のajax処理
'　|
'　|●kensakuAjax_GetHacchuCtrlData.asp
'　|　SVR画面部門リスト発注分類リスト表示制御処理時のajax処理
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
