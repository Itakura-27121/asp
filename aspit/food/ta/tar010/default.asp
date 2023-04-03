<%@ Language=VBScript %>
<% Option Explicit %>
<!--Revision 23.2.28 -->
<%
'************************************************************************
'*  ファイル名    : default.asp
'*  機能概要      : 初期画面を表示
'*  備考          :
'*  更新履歴      : Rev 11.6.16  新規作成 by T.Yamamura
'*                : Rev 12.1.31  NEC/日幸商事(No337)対応 by 高木
'*                : Rev 13.2.15  レスポンス改善 by 神田
'*                : Rev 13.9.3   合計は端数値引が加味されていたバグ対応 by 土井
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'*                : Rev 15.05.29 不具合修正いろいろ（対象期間の初期日付、販促券の単位、任意設定２の累計数） by 佐藤
'*                : Rev 15.05.29 No.15_060 取消項目追加及びレシート取消情報内訳機能 by 力久
'*                : Rev 16.6.21  売上ポータルのカレンダー内リンクから遷移かつ店舗ログイン時、内部的エラーになる不具合を修正 by 田坂
'*                : Rev 17.8.28  No.17_041 SVA_売上日報のINSERTにおけるタイムアウト改善 by 松尾
'*                : Rev 17.10.20 【保守対応】店舗ログイン時の内部エラー対応（help-1402） by 力久
'*                : Rev 19.8.2   No.19_019 売上日報支払内訳の名称の不具合の件 by tamura
'*                : Rev 19.08.29 No.18_015 軽減税率対応(s-57)  by 白水
'*                : Rev 19.10.29 No.19_035  ios12,android9対応(s-978)  by 川浪
'*                : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                : Rev 21.6.14   No.208 NEC集信売上区分取込処理拡張の件（s-1087） by 倉元
'*                : Rev 22.6.15  V2A9-391 NECモバイル　売上日報差額の件（help-7928） by 鈴木
'*                : Rev 22.7.7  V2A9-301 ios15-ipados15対応　by 村山
'*                : Rev 22.7.7  V2A9-301 ios15-ipados15対応　by 中間
'*                : Rev 22.9.27  【保守対応】V2A9-438 【売上日報】アクセス集中エラー(help-8202) by 松尾
'*                : Rev 22.11.25 V2A9-405 レスポンス向上対応 第1フェーズ by 白水
'*                : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../food/common/multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="../../ta/common/include.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/common.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/kigyo/KigyoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSelect_js.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/selectbox/tenpo/TenpoSearch_js.asp"-->

<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  版数　　　　　: 11.6.16
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.6.16 新規作成 by T.Yamamura
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TAR010"
	'詳細分析用
	call asMakeMain
	
	'セッションの値設定
	Call cfSessionSet
		
	'セッションチェック
	If Not cfValidateSessionConnection() Then
		Response.End()
	End If

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

%>

<% 'メイン処理呼出 %>
<!--#INCLUDE FILE="common.asp"-->