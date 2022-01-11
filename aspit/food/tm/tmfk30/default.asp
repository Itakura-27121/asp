<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 22.1.7 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「生産時間帯マスタ」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 16.1.8   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 酒匂
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk30/include_default.asp"-->
<%
'下の"tmfk30"にプログラムIDを設定後、このコメントを消してください'
SESSION("PROCID") = "tmfk30"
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
'　|●kensakuAjax_kensakuLayer.asp
'　|　検索レイヤの明細表示ajax処理
'　|
'　|●kensakuAjax_kigyoKihonSettei.asp
'　|　企業基本設定画面 表示ajax処理
'　|
'　|●kensakuAjax_kigyoKihonSetteiUpdate.asp
'　|　企業基本設定 登録・更新ajax処理
'　|
'　|●kensakuAjax_gyotaiTenpoSettei.asp
'　|　業態or店舗設定画面 表示ajax処理
'　|
'　|●kensakuAjax_gyotaiTenpoSetteiUpdate.asp
'　|　業態or店舗設定 登録・更新ajax処理
'　|
'　|●kensakuAjax_gyotaiTenpoSetteiDelete.asp
'　|　業態or店舗設定 削除ajax処理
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
