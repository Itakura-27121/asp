<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 20.1.20 -->
<%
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
'************************************************************************
'*  ファイル名　  : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.6.17 新規作成 by 池松
'*            　  : Rev 12.5.10 ﾒﾆｭｰCD型・桁数変更対応 by tamura
'*  　　　　　　　: Rev 13.1.24 直営FC別売上表示機能追加 by 神田
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'*         　     : Rev 15.6.4 <colgroup>廃止 by 田中
'*                : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) by 江崎
'*                : Rev 19.10.29 No.19_035  ios12,android9対応(s-978) by 川浪
'*                : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TAR170"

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