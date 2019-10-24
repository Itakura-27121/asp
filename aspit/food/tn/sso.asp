<%@ Language=VBScript %><% Option Explicit %>
<%Response.Buffer = True%>

<%
'************************************************************************
'*  ファイル名	: sso.asp
'*  機能概要	: シングルサインオン用ASP
'*  備考		:
'*  更新履歴	: 2014/06/09 新規登録 by 鈴木
'************************************************************************

    Dim agintDefault_SystemId	'システムID
    Dim agintDefault_URL		'システム単位の遷移先URL
    Dim agintSso_LogName		'システム単位のログ名

	'■変数セット
    agintDefault_SystemId =	SYS_PORTAL_ID_ORDER_SHIIRESAKI		'システムID
    agintDefault_URL = "tnf000/"		'システム単位の遷移先URL
    agintSso_LogName = "tnsso"		'システム単位のログ名

%>

<!--#INCLUDE FILE="../../food/common_t/ssocommon.asp"-->

