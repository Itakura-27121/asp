<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 16.10.7 default.asp -->
<%
'************************************************************************
'*  ファイル名    : default.asp
'*  機能概要      : 初期画面を表示
'*  備考          :
'*  更新履歴      : Rev 16.10.7 新規作成 by 吉村み
'                 : Rev 19.8.29 No.18_015 軽減税率対応⑥売上管理 by 廣瀬
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_html.asp"-->			
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_view.asp"-->	
<!--#INCLUDE FILE="../../../../food/common_t/vbs_vbscript_sub.asp"-->	
<!--#INCLUDE FILE="../../../../food/common/multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../../../food/common_t/layer/detailanalyze/include.asp"-->
<!--#INCLUDE FILE="../../../../drillDown.asp"-->
<!--#INCLUDE FILE="../../../ta/common/include.asp"-->
<!--#INCLUDE FILE="../../tafb60/default_vbsfunction.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<!--#INCLUDE FILE="../../tafb60/default_const.asp"-->
<!--#INCLUDE FILE="../../tafb60/default_dim.asp"-->
<%
'************************************************************************
'*  ファイル名    : default.asp
'*  機能概要　　　: 初期画面を表示
'*  備考　　  　　:
'*  更新履歴      : Rev 16.10.7 新規作成 by 吉村み
'************************************************************************

    If agblnDebugMode Then
        agstrLogName = "tafb60" & "_DebugMode"
    Else
        agstrLogName = "tafb60"
    End If

	'詳細分析用
	call asMakeMain
	
	'セッションの値設定
	Call cfSessionSet
		
	'セッションチェック
	If Not cfValidateSessionConnection() Then
		Response.End()
	End If
%>

<% 'メイン処理呼出 %>
<!--#INCLUDE FILE="kensakuLoad_meisai.asp"-->