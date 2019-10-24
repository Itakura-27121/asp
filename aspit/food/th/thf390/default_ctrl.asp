<!-- default_ctrl.asp -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->

<!--#INCLUDE FILE="../thf390/kensaku_common_vbs.asp"-->
<!--#INCLUDE FILE="../thf390/common_vbs.asp"-->
<!--#INCLUDE FILE="../thf390/include.asp"-->
<!--#INCLUDE FILE="../thf390/default_view.asp"-->

<!--#INCLUDE FILE="bumon/BumonSelect.asp"-->
<!--#INCLUDE FILE="bumon/BumonSelect_js.asp"-->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*	ファイル名	: default_ctrl.asp
'*	機能概要	: 初期画面表示制御
'*	備考		:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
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