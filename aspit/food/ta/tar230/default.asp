<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 23.4.20 -->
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
'*  ファイル名　　: default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 11.7.26 新規作成 by 池松
'*  　　　　　　　: Rev 12.1.23 出力レイアウト追加 by 神田
'*  　　　　　　　: Rev 12.11.16 iOS6,Android4対応 by 高木
'*  　　　　　　　: Rev 13.1.15 直営FC別売上表示機能追加 by 神田
'*                : Rev 14.10.21 includeファイルの変更  by 末永
'*                : Rev 15.1.5  計出力内容の追加  by 内田
'*                : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*                : Rev 21.1.19  No.223 売上モジュールにおける仕入価格表示の改修（s-1097） by 鈴木
'*                : Rev 23.4.20  V2A9-498 「予算実績（店舗別）」の保持期間の延長対応（s-1228） by 吉田
'************************************************************************
	'SESSIONIDを設定
	SESSION("PROCID") = "TAR230"

	'セッションの値設定
	Call cfSessionSet
		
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