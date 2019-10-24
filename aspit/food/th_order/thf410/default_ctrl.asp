<!-- default_ctrl.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<%'共通系INCLUDE'%>
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common/javascript.asp"-->
<!--#INCLUDE FILE="../../common/format.asp"-->
<%'セレクト・検索レイヤ関連INCLUDE'%>
<!--#INCLUDE FILE="../thf410/include.asp"-->
<%'個別INCLUDE'%>
<!--#INCLUDE FILE="../thf410/kensaku_common_vbs.asp"-->
<!--#INCLUDE FILE="../thf410/common_vbs.asp"-->
<!--#INCLUDE FILE="../thf410/default_view.asp"-->

<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名	: default_ctrl.asp
'*	機能概要	: 初期画面表示制御
'*	備考		:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
'*              : Rev 15.1.5    No.14_040 新受発注対応 by 安田
'************************************************************************
	
	call asMain
	
Sub asMain()
'************************************************************************
'*	ファイル名	: Sub asMain
'*	機能概要	: 初期処理
'*	備考		:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
	'--- セッションの値設定
	Call cfSessionSet		
	
	'--- セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If

	'--- 使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

	'--- 初期処理呼出
	if not afMainInit() then
	end if
	'--- 初期画面表示
	Call asCreateDefaultHtml()
	
end sub
%>