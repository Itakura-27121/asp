<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 21.12.28 -->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「客層別売上」・初期アクセスファイル(通常ログイン)
'*  備考        : 
'*  更新履歴    : Rev 11.7.14  新規作成 by 池松
'*              : Rev 12.11.16 iOS6,Android4対応 by 高木
'*              : Rev 13.6.4  「客単価」「金額」「金額構成比」追加 by 佐藤
'*              :              ※グラフの金額表示は未対応 by 高木
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 16.3.7   objConn.EXECUTEをcfExecuteSqlに差し替え、およびエラーメッセージ対応 by 吉村
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->			
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="common.asp"-->
<%
	'SESSIONIDを設定
	SESSION("PROCID") = "TAR150"

	'セッションの値設定
	Call cfSessionSet
		
	Call asMakeMain
	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'メイン処理呼出
	Call asMainInit()
	
	'画面表示
	Call asCreateHTML()
%>