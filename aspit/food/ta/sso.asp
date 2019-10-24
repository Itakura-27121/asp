<%@ Language=VBScript %><% Option Explicit %>
<%Response.Buffer = True%>

<%
'************************************************************************
'*  ファイル名	: sso.asp
'*  版数		: 001
'*  機能概要	: シングルサインオン用ASP
'*  備考		:
'*  更新履歴	: 2011/06/02 Ver 001 版数を001とする by 山村
'************************************************************************

    Dim agintDefault_SystemId	'システムID
    Dim agintDefault_URL		'システム単位の遷移先URL
    Dim agintSso_LogName		'システム単位のログ名

	'■変数セット
    agintDefault_SystemId =	SYS_PORTAL_ID_URIAGE		'システムID
    agintDefault_URL = "taf000/"		'システム単位の遷移先URL
    agintSso_LogName = "tasso"		'システム単位のログ名

%>

<!--#INCLUDE FILE="../common_t/ssocommon.asp"-->

