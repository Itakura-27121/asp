<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.1.22 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 調理工程表作成
'*  備考        : 
'*  更新履歴    : Rev 16.12.16 新規作成 by 八太
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'*              : Rev 19.8.6  No.19_020 調理工程表の栄養成分値表示不具合の対応 by tamura
'*              : Rev 23.4.11  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 24.8.9   V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'*              : Rev 25.1.22  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf090/include_default.asp"-->
<%
SESSION("PROCID") = "tcf090"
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
'　|●makeKouteihyo_***.asp
'　|　工程表作成画面の処理
'　|
'　|●makeKouteihyoAjax_delete.asp
'　|　工程表作成コマンド部「削除」実行時のajax処理
'　|
'　|●makeKouteihyoAjax_koukai.asp
'　|　工程表作成コマンド実行後「公開」実行時のajax処理
'　|
'　|●makeKouteihyoAjax_loadImageUploader.asp
'　|　調理工程タブでの工程追加に伴う画像アップローダーの作成ajax処理
'　|
'　|●makeKouteihyoAjax_refreshShokuzaiTab.asp
'　|　使用食材タブ再表示ajax処理
'　|
'　|●makeKouteihyoAjax_save.asp
'　|　工程表作成コマンド部（プレビュー、一時保存、作成完了）実行時のajax処理
'　|
'　|●makeKouteihyoAjax_validate.asp
'　|　工程表作成コマンド実行時の入力チェックajax処理
'　|
'　|●makeKouteihyoAjax_wactchng.asp
'　|　工程表公開後の公開処理バッチ監視ajax処理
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
