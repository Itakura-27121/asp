<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 23.2.28 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common/javacheck.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_sql.asp"-->
<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../ta/common/include.asp"-->
<!--#INCLUDE FILE="../../ta/common/selectbox/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/common.asp"-->								<%' 共通%>
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect.asp"-->					<%' 企業セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/kigyo/KigyoSelect_js.asp"-->					<%' 企業セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect.asp"-->					<%' 店舗セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSelect_js.asp"-->					<%' 店舗セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch.asp"-->					<%' 店舗検索レイヤー%>
<!--#INCLUDE FILE="../../common_t/selectbox/tenpo/TenpoSearch_js.asp"-->					<%' 店舗検索レイヤー(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/chiku/ChikuSelect.asp"-->					<%' 地区セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/chiku/ChikuSelect_js.asp"-->					<%' 地区セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../common_t/selectbox/gyotai/GyotaiSelect.asp"-->					<%' 業態セレクトボックス%>
<!--#INCLUDE FILE="../../common_t/selectbox/gyotai/GyotaiSelect_js.asp"-->				<%' 業態セレクトボックス(JavaScript)%>
<!--#INCLUDE FILE="../../../drillDown.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="kensaku.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="crw_js.asp"-->
<!--#INCLUDE FILE="kensaku_js.asp"-->
<%
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.6.2 新規作成  by 池松
'*          　　　: Rev 11.12.12 Sorﾛｸﾞｲﾝ時に部門/ｸﾞﾙｰﾌﾟ選択でSQLｴﾗｰとなるﾊﾞｸﾞ対応  by 土井
'*          　　　: Rev 12.5.9 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*          　　　: Rev 13.1.18 直営FC別売上表示機能追加 by 神田
'*          　　　: Rev 14.10.15 Include削減、SQLの無駄な空白削除(SVFでエラーになるため） by　Yamamura
'*          　　　: Rev 14.11.6 件数が多い時の不具合対応 by　Yamamuchi
'*                : Rev 15.5.27 応答なし対応(colgroup削除) by tamura
'*                : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*                : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TAR160"

	call asMakeMain

	'セッションの値設定
	Call cfSessionSet
		
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

	'初期処理呼出
	Call asMainInit()
	
	'HTML作成
	Call asCreateHTML()
%>