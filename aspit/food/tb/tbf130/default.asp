<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Revision 14.11.20 -->
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/vbs_multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->		            <% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->	        <% 'VBScript標準関数ファイル（HTML用機能） %>
<!--#INCLUDE FILE="../../common/javacheck.asp"-->		            <% 'javascript標準関数ファイル(スクリプト作成) %>
<!--#INCLUDE FILE="const.asp"-->
<!--#INCLUDE FILE="command.asp"-->
<!--#INCLUDE FILE="command_js.asp"-->
<!--#INCLUDE FILE="error.asp"-->
<!--#INCLUDE FILE="title.asp"-->
<!--#INCLUDE FILE="upload.asp"-->
<!--#INCLUDE FILE="upload_js.asp"-->
<%
'************************************************************************
'*  ファイル名　: default.asp
'*  機能概要　　: 初期画面表示
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.2 新規作成 by 神田
'*  　　　　　　: Rev 14.11.20 HTTP500エラー対応(include見直し) by 江崎
'************************************************************************
%>

<%
	SESSION("PROCID") = "TBF130"

	'メイン
	Call asMain()


Sub asMain()

	'セッションの値設定
	Call cfSessionSet
	
	'セッションチェック
	If Not cfSessionChk() Then Exit Sub

	'使用可能ユーザであるかどうかチェック
	Call csCheckUseFunction(SESSION("PROCID"))

	'エラーCD初期化
	aplngErrorCd = 0
	'フェーズ設定
	apstrPhase = CStr(Request("hidPhase"))
	'アップロード結果設定
	apstrUploadResult = CStr(Request("resultUpload"))


	'DB接続
	If Not cfConnectDatabase() Then
		'DB接続エラー
		aplngErrorCd = 99
	Else

		If apstrUploadResult = "" Then
			If apstrPhase = P_CON_PHASE_DOWNUOLAD Then
			'★★★ファイルレイアウトDL★★★
				Call asDownLoadCSV()
				Exit Sub
			Else
			'★★★初期設定★★★
				'コントロールマスタ取得
				Call afGetMasterReceiveFilePath()
				'アップロードファイル名指定
				Session("UploadFileName") = "kintaiyotei"
			End If
		Else
		'★★★アップロード結果★★★
			aplngErrorCd = P_CON_ERR_UPLOAD_RESULT
		End If

		'DB接続解除
		Call cfCloseDatabase

	End If

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%'* 共通部分のJavaScript / css *
Call csIncludeCommonCssHtmlHeader()
Call csIncludeCommonJavascriptHtmlHeader()%>
<%'* 個別のJavaScript *
Call asJavaScript_Command()
Call asJavaScript_Upload()
%>
<!-- 共通CSS -->
<link rel="StyleSheet" type="text/css" href="<%= TB_CSS %>">
<title><%= P_CON_TITLE %></title>
</head>

<body>

<div class="divHeader">

	<div class="divCommand">
		<%Call asMakeHtml_Command()%>
	</div>

	<div class="divTitle" style="width:820px;">
		<%Call asMakeHtml_Title()%>
	</div>
	
</div>

<div class="divMain">
<%If aplngErrorCd <> 0 Then
	'--エラーおよびメッセージ画面-----

	Call asMakeHtml_Error(aplngErrorCd)%>

<%Else
	'--エラー無し-----%>

	<%'アップロード部%>
	<div id="divMeisai" style="width:820px; margin-top:80px; display:inline;" align="center">
		<%Call asMakeHtml_Upload()%>
	</div>

<%End If%>
</div>

</body>
</html>
<%
End Sub
%>
