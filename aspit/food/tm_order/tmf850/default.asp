
<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.2.22 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 在庫基本マスタ・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 15.02.20 新規作成 by 田中
'*  　　　　    : Rev 16.03.01 No.15_068 配送部門の振替伝票制御 by 江崎
'*  　　　　    : Rev 16.05.09 No.16_009 棚卸入力検索条件(半製品）追加 by 江崎
'*  　　　　    : Rev 16.05.30 No.16_007 ホンダ開発(病院給食) 備考追加 by 佐藤
'*              : Rev 17.9.25  【保守対応】旧→新在庫への切替時タイムアウトエラー改善(help-1542) by 末永
'*              : Rev 18.6.27 【ASPIT要望】項目の文言変更（help-2554） by 末永
'*              : Rev 19.9.4 No.19_018  月末棚卸を行う際の未来日チェックに関する改修の件(s-958) by 田中(瑞)
'*              : Rev 22.2.22 No.240  棚卸入力における半製品の評価単価自動更新（s-1100） by 川上
'*              : Rev 22.2.22 No.281  在庫単価計算方法に年別総平均法を追加（s-1110）by 鷺山
'************************************************************************
%>
<!--#INCLUDE FILE="../tmf850/include_default.asp"-->
<%
'下の"tmf850"にプログラムIDを設定後、このコメントを消してください'
SESSION("PROCID") = "tmf850"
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
'　|●kensakuAjax_update.asp
'　|　登録更新処理時のajax処理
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
