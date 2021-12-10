<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 21.11.29 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common/javacheck.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.6.4 新勤怠管理4次フェーズ対応 by 池松
'*              : Rev 14.11.11 明細画面の表示内容を選択状態に修正 by 藤本
'*              :              INCLUDEファイルの削減 by 藤本
'*              : Rev 15.8.17 No15-035 店舗ごとに部署作成・時間表記対応 by 力久
'*              : Rev 16.1.13 tb/common → tb/common_old に変更（エラー検知ログ未対応のため）  by 土井
'*              : Rev 21.11.29 No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No11&21 by 吉村
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TEF110"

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

