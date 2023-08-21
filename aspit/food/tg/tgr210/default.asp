<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.8.18 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「棚卸一覧」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 15.2.4 新規作成 by 藤本
'*              : Rev 15.6.11 店舗ﾛｸﾞｲﾝ時に発注分類セレクトが動かなくなるバグの修正 by 藤本
'*              : Rev 15.9.3  No.15_050 エラー検知、操作ログ取得 新規関数導入 by 末永
'*      		: Rev 15.10.6 発注分類の開始日終了日の絞り込み判断を修正 by 森川
'*      		: Rev 16.2.2 レスポンス対策(WITH NOLOCKヒント追加、一部SQL見直し) by 山村
'*              : Rev 16.2.16  №15_084 棚卸一覧表の表示順項目の並び順変更 by 高木
'*              : Rev.16.6.9 No.16_007 ホンダ開発  by 末永
'*              : Rev 17.10.2  3行毎の罫線表示誤り及び、同一食材名称で2行目以降の名称＋規格が非表示となってしまう帳票不具合対応 by 力久
'*              : Rev 18.2.22 No.17_082 未検品一覧、棚卸一覧表、棚卸記入表のタイムアウトエラー改善 (s-814) By 矢俣
'*              : Rev 18.9.12 No.18_037 レスポンス改善(s-867) By 松尾
'*              : Rev 21.10.26 No.294 接続APサーバー切替り対応(棚卸モジュール) SESSIONID、ｻｰﾊﾞｰ名削除 AspitID追加 by 横尾
'*              : Rev 22.2.18  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 22.5.13  V2A9-375 棚卸一覧表 企業単位と店舗単位の相違について（help-7817） by 鈴木
'*              : Rev 22.7.7  V2A9-301 iOS15・iPadOS15対応(s-1139) by 川上
'*              : Rev 23.2.8 V2A9-398 棚卸関連機能の改修（先行着手分） by 村山
'*              : Rev 23.3.20 V2A9-419 iOS16-Android12対応(s-1161) by 鷺山
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'************************************************************************
%>
<!--#INCLUDE FILE="../tgr210/include_default.asp"-->
<%
SESSION("PROCID") = "tgr210"
If apblnConst_DebugMode Then
    apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_NORMAL


Call asInitialize_Default()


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
'　|●kensakuAjax_preview.asp
'　|　プレビュー表示時のajax処理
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
