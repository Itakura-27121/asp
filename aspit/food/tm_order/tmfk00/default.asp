<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 24.9.19 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 食材使用可否取扱終了設定
'*  備考        :
'*  更新履歴    : Rev 16.1.6 新規作成 by　八太
'*              : Rev 16.8.17 食材検索レイヤーで食材マスタの使用期間外の食材が検索できるよう修正 by 森川
'*              : Rev 16.10.31 タイムアウトエラー対応 by 末永
'*              : Rev 17.9.8  (No.17_020 発注締不正データ防止完全対応（s-14）) by 藤本
'*              : Rev 18.9.26  No.18_041  食材マスタ関連機能改修(s-715,s-756,s-798,s-797,s-802,s-847,s-859,s-873) by 松尾
'*              : Rev 19.8.7  レスポンス対応（暫定版） by 土井
'*              : Rev 19.9.24  No.19_026 レスポンス対応 by 川村
'*              : Rev 20.2.7   No.96 【保守】食材使用可否・取扱終了設定から食材承認一覧へ遷移時に旧画面(asp)が表示される対応 by tamura
'*              : Rev 20.5.25  No.154 店舗を基準に設定する場合の「使用選択設定」の表示制御(help-5587) by 川村
'*              : Rev 20.10.14 【保守対応】No.195 食材名称が正常に表示されない（食材使用可否・取扱終了設定） by 松尾
'*              : Rev 21.11.19 【保守対応】help-7186 食材使用可否取扱終了設定のヘルプ案内の表示 by 井上
'*              : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'*              : Rev 24.9.19 V2A9-1053 チャットボット、Fullstarの画面埋込共通化の改修（s-1332） by 白水
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk00/include_default.asp"-->
<%
SESSION("PROCID") = "tmfk00"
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
'　|●kensakuAjax_update.asp
'　|　明細更新処理時のajax処理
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
