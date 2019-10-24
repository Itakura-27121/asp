<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 13.6.22 default.asp -->
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../tmfi60/common_vbs.asp"-->
<%
'************************************************************************
'*	ファイル名		: default.asp
'*	機能概要		: 納品先マスタ：開始画面
'*	備考			:
'*	更新履歴		: Rev 13.1.29 新規作成 by 福岡
'*	　　　　		: Rev 13.6.22 ｾﾝﾀｰﾌｨｰ対応 by 酒匂
'************************************************************************

	SESSION("PROCID") = "TMFI60"
%>
	<!--#INCLUDE FILE="../tmfi60/default_common.asp"-->
