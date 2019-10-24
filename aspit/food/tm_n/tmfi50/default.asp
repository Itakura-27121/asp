<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 16.2.25 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「食材管理設定マスタ」・初期画面を表示
'*  備考        : (tmfj70が標準。tmfi50はアメイズ専用)
'*  更新履歴    : Rev 12.11.7 新規作成 by 井上
'*              : Rev 13.2.19 発注分類・中分類・適正在庫用項目を追加 by 神田
'*              : Rev 16.2.25  No.15_015 食材ステータス管理 [M_業態別食材終了日設定]の追加に対応 By 吉村
'************************************************************************

	'SESSIONIDを設定
	SESSION("PROCID") = "TMFI50"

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