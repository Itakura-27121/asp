<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 17.2.22 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 「時間別客層売上」・初期アクセスファイル(ＦＣザー)
'*  備考        : 
'*  更新履歴    : Rev 17.2.22 No.16_083 TECPOS 客層別売上集信対応 新規作成 by 吉村み
'************************************************************************************
%>
<!--#INCLUDE FILE="../tarc10/include_default.asp"-->
<%
'下の"kigyo2"にプログラムIDを設定後、このコメントを消してください'
SESSION("PROCID") = "tarc12"
If agblnDebugMode Then
	agstrLogName = SESSION("PROCID") & "_DebugMode"
Else
	agstrLogName = SESSION("PROCID")
End If
aplngFcMode = G_CON_FC_MODE_SER


Call asInitialize_Default()


'　============================================================================
'　|フォルダ説明・ファイル説明は通常ログイン用のdefault.aspを参照してください
'　============================================================================
%>
