<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 25.4.16 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「生産計画入力」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 16.1.5   No.15_021 生産管理(ベーカリー店舗内向け) 新規作成 by 吉村
'*              : Rev 16.4.1   フェーズ２・累計計算の修正 by 吉村
'*              : Rev 16.5.24  追加対応（SKUの計算式変更・Enter遷移追加・レイアウトの一部修正） by 吉村
'*              : Rev 21.12.7  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'*              : Rev 22.1.17  No.268 生産計画発注リスト出力条件の追加 by 鈴木
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 25.4.16  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366）by 川﨑
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf010/include_default.asp"-->
<%
SESSION("PROCID") = "tcf010"
If agblnDebugMode Then
    agstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    agstrLogName = SESSION("PROCID")
End If
aplngFcMode = G_CON_FC_MODE_NORMAL


Call asInitialize_Default()
'
'
'ファイル説明（画面依存）
'　================================================================
'　|
'　|●kensaku_***.asp
'　|　検索画面の処理
'　|
'　|●kensaku_js.asp
'　|　生産計画入力画面のJavaScriptの処理全般（カレンダー除く）
'　|
'　|●kensakuLoad_meisai.asp
'　|　店舗別日別明細画面のajax処理
'　|
'　|●kensakuLoad_menu_meisai.asp
'　|　ﾒﾆｭｰ別生産計画入力画面のajax処理
'　|
'　|●menu_meisai_ajax_sync.asp
'　|　明細画面情報をワークDB反映する処理
'　|
'　|●kensakuAjax_ruikeiLayer.asp
'　|　累計金額/原価表示レイヤのajax処理
'　|
'　|●kensakuLoad_bunruiBetsuLayer.asp
'　|　商品分類別表示レイヤのajax処理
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
'
'
'ファイル説明（参考）
'　================================================================
'　|
'　|●food/tc/common/calender/tc_calender_js.asp
'　|　反映元生産計画日/実績日カレンダーのためkensaku_js.aspから参照
'　|
'　================================================================
%>
