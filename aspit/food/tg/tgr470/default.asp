<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.8.18 default.asp -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「棚卸分析比較表」・初期アクセスファイル(通常ログイン)
'*  備考        : 【標準版】(※tgr420はアメイズ専用)
'*  更新履歴    : Rev 15.2.6   No.14_045 新在庫棚卸管理システム対応
'*              :              ※アメイズ版と分離するためTGR420を流用し新規作成　by 森川
'*              : Rev 17.4.18 回転数の桁数処理修正 by 末永 
'*              : Rev 19.10.30 No.19_037 棚卸変換倍率の計算式変更(s-957) by 力久 
'*              : Rev 19.11.19 No.19_035  ios12,android9対応(s-978) by 川浪
'*              : Rev 19.12.23 No.66  【保守】棚卸分析比較表棚卸数表示不具合 by 力久 
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 20.6.8   No.155 棚卸分析比較表の数量表示(help-5603) by 川村
'*              : Rev 21.9.17  No.288 【保守対応】棚卸分析比較表 評価単価(help-7057) by 鈴木
'*              : Rev 22.2.21  No.240 棚卸入力における半製品の評価単価自動更新（s-1100） by 鈴木
'*              : Rev 23.1.26  V2A9-398 棚卸関連機能の改修（s-1172）※先行着手分 吉村
'*              : Rev 23.3.20 V2A9-419 iOS16-Android12対応(s-1161) by 鷺山
'*              : Rev 23.3.24  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 23.8.18 V2A9-281 在庫単価計算方法に年別総平均法を追加（s-1110） by 川村
'*              : Rev 25.4.3  V2A9-1042 棚卸金額参照テーブルの標準化（s-1323）） by メーダーヴィ
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/kigyo/KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/tenpo/TenpoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/bumon/BumonSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_dai_bunrui/ShokuzaiDaiBunruiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shokuzai_chu_bunrui/ShokuzaiChuBunruiSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/shiiresaki/ShiiresakiSearch_js.asp"-->

<%'店舗ﾛｸﾞｲﾝ時の店舗インデックス取得用 %>
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->

<!--#INCLUDE FILE="../tgr470/const.asp"-->
<!--#INCLUDE FILE="../tgr470/default_html.asp"-->
<!--#INCLUDE FILE="../tgr470/default_js.asp"-->
<!--#INCLUDE FILE="../tgr470/default_vbs.asp"-->

<!--#INCLUDE FILE="../tgr470/meisai_html.asp"-->
<!--#INCLUDE FILE="../tgr470/meisai_js.asp"-->
<!--#INCLUDE FILE="../tgr470/meisai_vbs.asp"-->


<%
SESSION("PROCID") = "TGR470"
If apblnConst_DebugMode Then
    apstrLogName = SESSION("PROCID") & "_DebugMode"
Else
    apstrLogName = SESSION("PROCID")
End If
apintFcMode = G_CON_FC_MODE_NORMAL


Call asInitialize_Default()


'ファイル説明
'　================================================================
'　|
'　|●default_***.asp
'　|　画面処理と表示の制御、全画面共通の処理
'　|
'　|●meisai_***.asp
'　|　明細検索、表示画面の処理
'　|
'　|●const.asp
'　|　各種定数および、定数的に使用するモジュールグローバル変数を宣言
'　|
'　|●command.asp
'　|　画面コマンドボタン部のHTML
'　|
'　|●error.asp
'　|　エラー画面のHTML
'　|
'　|●pop_pdf.asp
'　|　帳票出力ポップアップ画面
'　|
'　|●program.css
'　|　プログラム固有のスタイルシート
'　|
'　|●title.asp
'　|　画面タイトル部のHTML
'　|
'　================================================================
%>
