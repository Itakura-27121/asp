<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 24.8.22 default.asp -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期アクセスファイル
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 14.10.17 ﾒﾆｭｰで食材追加時、企業食材であればM_企業仕入先を考慮する by 西野
'*              : Rev 15.5.7   複数店舗指定での食材指定変更食材検索部の不具合修正 by tamura
'*              : Rev 15.6.24  DLLからEXE起動に変更・処理状況表示対応 by 安田
'*              : Rev 16.2.25  No.15_082 新レシピアップロード食材コード括弧付対応（個別フォルダ対応） by 高木
'*              : Rev 17.1.11 No.16_059 レシピPJ(調理工程表) by 力久
'*              : Rev 17.5.25 No.17_007 レシピマスタのダウンロード（s-687）by チュン
'*              : Rev 18.8.31 No.18_039 レシピ原価更新時のレスポンス改善(s-871) by 松尾
'*              : Rev 18.11.30 食材指定変更を業態側で更新後、店舗側で原価更新を実施しても更新されない不具合を修正 by 末永
'*              : Rev 22.1.18  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'*              : Rev 22.2.2   No.262 廃棄入力、レシピメニューマスタ画面で不使用食材・半製品を非表示にしたい（s-1123） by 鈴木
'*              : Rev 22.6.20 V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'*              : Rev 22.11.21 V2A9-457【保守対応】【タイムアウトエラー】食材指定変更 暫定対応 help-8633 by 西野
'*              : Rev 23.1.23  V2A9-490【保守対応】新メニュー部門選択時の不具合対応 help-8928 by 西野
'*              : Rev 23.3.17  V2A9-557【保守対応】レシピマスタでエラーが表示される(help-9210) by 末永
'*              : Rev 23.10.11 V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 24.4.19  V2A9-513 レシピマスタ原価の税込み表示対応 (s-1202) by 伊藤
'*              : Rev 24.8.7 V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 鶴丸
'*              : Rev 24.8.22  V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->
<!--#INCLUDE FILE="../common/tmf310RecipeLayer_ajax_js.asp"-->
<!--#INCLUDE FILE="../tmf310/const.asp"-->
<!--#INCLUDE FILE="../tmf310/common_js.asp"-->
<!--#INCLUDE FILE="../tmf310/guidance_html.asp"-->
<!--#INCLUDE FILE="../tmf310/guidance_js.asp"-->
<!--#INCLUDE FILE="../tmf310/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmf310/meisai_html.asp"-->
<!--#INCLUDE FILE="../tmf310/meisai_js.asp"-->
<!--#INCLUDE FILE="../tmf310/meisai_vbs.asp"-->
<!--#INCLUDE FILE="../tmf310/default_html.asp"-->
<!--#INCLUDE FILE="../tmf310/default_js.asp"-->
<!--#INCLUDE FILE="../tmf310/default_vbs.asp"-->
<!--#INCLUDE FILE="../tmf310/uploadhistory_js.asp"-->
<!--#INCLUDE FILE="../tmf310/syokuzai_common_js.asp"-->
<!--#INCLUDE FILE="../tmf310/recipe_ajax_search_js.asp"-->


<%
SESSION("PROCID") = "TMF310"
If agblnDebugMode Then
    agstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    agstrLogName = SESSION("PROCID")
End If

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
'ファイル説明
'　================================================================
'　|
'　|●default_***.asp
'　|　画面処理と表示の制御、全画面共通の処理
'　|
'　|●meisai_***.asp
'　|　明細検索画面の処理
'　|
'　|●meisai_ajax_search_***.asp
'　|　明細検索結果画面の処理
'　|  食材変更処理
'　|  原価更新処理
'　|
'　|●recipe_ajax_search_***.asp
'　|　レシピ設定画面の処理
'　|
'　|●syokuzai_layer_vbs.asp
'　|　食材設定画面レイヤ起動時の処理
'　|
'　|●syokuzai_pop_vbs.asp
'　|　食材設定画面ポップアップウィンドウ起動時の処理
'　|
'　|●syokuzai_pop_html.asp
'　|●syokuzai_pop_js.asp
'　|　食材設定画面(レイヤ・ポップアップウィンドウ共通)
'　|
'　|●upload_iframe_***.asp
'　|　アップロード画面インラインフレーム
'　|
'　|●uploadhistory_***.asp
'　|　アップロード履歴画面(アップロードメイン画面)
'　|
'　|●attache_iframe_***.asp
'　|　添付資料画面インラインフレーム
'　|
'　|●attache_***.asp
'　|　添付資料メイン画面
'　|
'　|●attache_syohininfo_download.asp
'　|　添付資料画面商品情報ダウンロード処理
'　|
'　|●guidance_***.asp
'　|　ガイダンス画面
'　|
'　|●status_TMF310.asp
'　|　ガイダンス画面
'　|
'　|●const.asp
'　|　各種定数を宣言
'　|
'　|●command.asp
'　|　画面コマンドボタン部のHTML
'　|
'　|●error.asp
'　|　エラー画面のHTML
'　|
'　|●tmf310.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
%>