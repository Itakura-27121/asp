<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 23.3.24 -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common/javacheck.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->

<!--#INCLUDE FILE="../../common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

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
'*  更新履歴　　　: Rev 13.4.25 新規作成 by 佐藤
'*          　    : Rev 13.8.8  人件費複数計上バグ対応 by 土井
'*          　    : Rev 15.4.21 対象期間項目・ｻﾌﾞﾀｲﾄﾙ追加 by 末永
'*          　    : Rev 17.8.9 日次損益表・店舗別日次損益表への振替原価反映(S-565) by 矢俣
'*          　    : Rev 19.2.4 No.17_088 勤怠大改修PJ_2次（s-682） by 岩武
'*                : Rev 19.3.20 勤怠基本マスタ未登録時のバグ対応 by 岩武
'*                : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                : Rev 21.5.19  No.175 FC機能の強化 by 倉元
'*                : Rev 23.3.6  V2A9-502 日次損益表と勤怠一覧表（日別）の人件費が合わない不具合対応(help-8899) by 末永
'*                : Rev 23.3.24  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TFR020"

	'セッションの値設定
	Call cfSessionSet
		
	Call asMakeMain
	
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

