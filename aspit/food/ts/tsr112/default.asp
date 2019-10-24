<%@ Language=VBScript %>
<% Option Explicit %>
<!-- Rev 16.2.22 default.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 食材別推移表・初期アクセスファイル(ＦＣザー)
'*  備考        : 
'*  更新履歴    : Rev 16.2.22 新規作成 by 藤本
'************************************************************************
%>
<!--#INCLUDE FILE="../tsr110/include_default.asp"-->
<%
'下の"kigyo2"にプログラムIDを設定後、このコメントを消してください'
SESSION("PROCID") = "tsr112"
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
