<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 24.8.7 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「調理工程表一覧」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 17.2.6 No.16_059 レシピPJ(調理工程表) 新規作成 by 森川
'*              : Rev 22.1.7   No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
%>
<!--#INCLUDE FILE="../tcf080/include_default.asp"-->
<%
SESSION("PROCID") = "tcf080"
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
'　|●kensaku_***.asp
'　|　検索画面の処理
'　|
'　|●kensakuLoad_meisai.asp
'　|　明細検索処理時のajax処理
'　|
'　|
'　|［レイアウト一括変更レイヤ］
'　|●kensakuLoad_ChangeLayoutAllLayer.asp
'　|●kensakuLoad_ChangeLayoutAllLayer_js.asp 
'　|　レイアウト一括変更レイヤのajax処理・JavaScript関数定義
'　|●kensakuLoad_ChangeLayoutAllLayerAjax_getCount.asp
'　|　レイアウト一括変更レイヤ・対象調理工程表件数取得のajax処理
'　|●kensakuLoad_ChangeLayoutAllLayerAjax_update.asp
'　|　レイアウト一括変更レイヤ・一括変更処理時のajax処理
'　|
'　|
'　|［レイアウト選択レイヤ］
'　|●kensakuLoad_ChoiceLayoutLayer.asp
'　|●kensakuLoad_ChoiceLayoutLayer_js.asp
'　|　レイアウト選択レイヤのajax処理・JavaScript関数定義
'　|
'　|
'　|［調理工程表一括複写レイヤ］
'　|●kensakuLoad_CopyChoriKouteihyoAllLayer.asp
'　|●kensakuLoad_CopyChoriKouteihyoAllLayer_js.asp
'　|　調理工程表一括複写レイヤのajax処理・JavaScript関数定義
'　|●kensakuLoad_CopyChoriKouteihyoAllLayerLoad_SearchGyotaiTenpo.asp
'　|　調理工程表一括複写レイヤの業態店舗検索のajax処理
'　|●kensakuLoad_CopyChoriKouteihyoAllLayerLoad_CopyExecute.asp
'　|　調理工程表一括複写レイヤの複写処理のajax処理
'　|
'　|
'　|［調理工程表の複写レイヤ］
'　|●kensakuLoad_CopyChoriKouteihyoLayer.asp
'　|●kensakuLoad_CopyChoriKouteihyoLayer_js.asp
'　|　調理工程表の複写レイヤのajax処理・JavaScript関数定義
'　|●kensakuLoad_CopyChoriKouteihyoLayerLoad_SearchMenu.asp
'　|　調理工程表の複写レイヤのメニュー検索のajax処理
'　|●kensakuLoad_CopyChoriKouteihyoLayerAjax_PrepareTCF090.asp
'　|　調理工程表の複写レイヤのTCF090ポップアップ前準備のajax処理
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
