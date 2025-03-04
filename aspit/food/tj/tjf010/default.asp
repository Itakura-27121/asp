<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 25.2.28 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/s_kigyo/S_KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/s_kigyo/S_KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/s_kigyo/S_KigyoSearch.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/s_kigyo/S_KigyoSearch_js.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/s_kamoku/S_KamokuSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/eigyosho/EigyoshoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_shiiresaki/shiiresaki_haisou_pattern/ShiiresakiHaisouPatternSelect_js.asp"-->
<!--#INCLUDE FILE="../../tj/common/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->

<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<%
'************************************************************************
'*  ファイル名: default.asp
'*  機能概要　: 初期画面表示
'*  備考　　　:
'*  更新履歴　: Rev.11.11.16 新規作成 by 田坂
'*  　　　　　: Rev.12.6.15  出力パターンの追加、受注内容の画面表示 by 神田
'*   　　　　 : Rev 12.9.19  発注コメント機能追加 by tamura
'*  　　　　　: Rev.13.2.4   納品先追加対応(広島駅弁当) by 渡邉
'*   　　　　 : Rev 14.7.15  include修正 by 山村
'*            : Rev 14.12.4  発注区分対象追加対応 by 藤本
'*            : Rev 16.2.5   明細表示時（食材単位）の総合計の不具合修正 by 森川
'*            : Rev 17.9.5  【保守対応】(20170810 返品伝票加算調査)返品伝票が加算されてしまうバグを修正 by 藤本
'*            : Rev 18.2.15  No.18_004 ASPITサーバー移行に伴うプログラム改修(s-826) SQLNCLI使用停止 by tamura
'*            : Rev 18.10.31 全営業所の受注予定照会DL機能(s-895) by 石川
'*            : Rev 19.4.4  【保守対応】ダウンロード時タイムアウト対応(LOOP JOIN 追加)  by tamura
'*            : Rev 19.4.11 【保守対応】ダウンロード時タイムアウト対応(OPTION(RECOMPILE) 追加)  by tamura
'*            : Rev 19.6.11 【保守対応】ダウンロード時タイムアウト対応(VJ_受注データDL2廃止 食材共通関数使用)  by tamura
'*            : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*            : Rev 23.3.9  V2A9-419 iOS16・Android12対応(s-1161) by 川上
'*            : Rev 23.5.10 V2A9-488トーホー様買掛システム（1次フェーズ）（s-1190） by 中間
'*            : Rev 24.1.15  V2A9-861 トーホー様買掛システム（2次フェーズ）（s-1263） by 白水
'*            : Rev 24.3.21  V2A9-470 仕入先自社管理コードの項目追加（s-1198） by 鶴丸
'*            : Rev 24.4.5 V2A9-1037 Fullstar 、チャットBOT埋め込み対応の件(help-11339) by 阿部
'*            : Rev 24.7.17 V2A9-856 iOS17・Android13対応（s-1248） by 堺
'*            : Rev 24.8.27 【保守対応】受注照会のアクセス集中エラー（help-12254）  by 村山
'*            : Rev 24.9.19  V2A9-1053 チャットボット、Fullstarの画面埋込共通化の改修（s-1332） by 白水
'*            : Rev 24.9.20  V2A9-1081 トーホー様買掛案件の追加対応2次 (s-1343)  by メーダーヴィ
'*            : Rev 24.10.7  V2A9-516 配送締め時間設定の簡素化について（s-1231）  by 伊藤
'*            : Rev 24.11.8 【保守対応】受注照会画面の発注コメントが表示されない不具合を修正（help-12756）  by 末永
'*            : Rev 25.2.28  V2A9-1092 トーホー様買掛案件の追加対応（3次）（s-1353） by 川村
'************************************************************************
    SESSION("PROCID") = P_CON_PROGRAM_ID
    
    'メイン
    Call asMain
%>