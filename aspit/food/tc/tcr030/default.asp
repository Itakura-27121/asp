<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.1.17 -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「生産計画書」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 16.1.20   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 佐藤
'*              : Rev 16.5.24   No.15_021 生産管理追加対応(ベーカリー店舗内向け) 累計行を追加 by 佐藤
'*              : Rev 16.7.15   afUpdateWork_KijiInfo(kensakuAjax_preview.asp)のタイムアウトを2分に変更 by 吉村
'*              : Rev 22.1.17  No.268 生産計画発注リスト出力条件の追加 by 鈴木
'************************************************************************
%>
<!--#INCLUDE FILE="../tcr030/include_default.asp"-->
<%
SESSION("PROCID") = "tcr030"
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
'　|●kensakuAjax_preview.asp
'　|　プレビュー時のajax処理
'　|
'　|●pop_pdf.asp
'　|　PDF画面表示用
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
