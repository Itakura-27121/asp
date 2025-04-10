<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 25.4.10 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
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
'*  ファイル名  : default.asp
'*  機能概要    : 初期画面を表示
'*  備考        :
'*  更新履歴    : Rev 12.4.3   新勤怠管理3次フェーズ対応 by 池松
'*              : Rev 12.6.13  月給人件費の応援対応      by 西野
'*              : Rev 14.10.21 includeファイルの変更  by 末永
'*              : Rev 15.1.5   返品伝票の金額が原価実績で加算されているバグ修正 by 鈴木
'*              : Rev 16.12.15 No.16_061 FL管理表改修とスーパーバイザー機能 by 力久
'*              : Rev 18.8.21  売上カレンダーと売上比較分析の対象曜日に祝日項目の追加 by 川村
'*              : Rev 21.4.12  No.209 売上管理　FL管理表の機能追加（s-1086） by 松尾
'*              : Rev 21.5.26  No.175 FC機能の強化  by 倉元
'*              : Rev 23.2.28  V2A9-419 iOS16・Android12対応（s-1161） by メーダーヴィ
'*              : Rev 24.8.6   V2A9-856 iOS17・Android13対応（s-1248） by 堺
'*              : Rev 25.4.10  V2A9-1105 スマートフォン・タブレット端末のAndroid14対応（s-1366） by メーダーヴィ
'************************************************************************
	'SESSIONIDを設定
	SESSION("PROCID") = "TAR940"

	'セッションの値設定
	Call cfSessionSet
		
	'セッションチェック
	If Not cfValidateSessionConnection() Then
		Response.End()
	End If

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))
	
	'メイン処理呼出
	Call asMainInit()
	
	'画面表示
	Call asCreateHTML()
%>
