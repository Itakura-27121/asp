<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : download_check_Ajax.asp
'*  機能概要    : ダウンロード前のajaxチェック処理
'*  備考        : 
'*  更新履歴    : Rev 17.10.12 No.17_063 エラー改善_出荷確定一覧、勤怠データダウンロード、発注状況一覧(s-789) by 吉村み
'************************************************************************
        
    '--------------------------------------------------------
    ' 原因調査用のログを出力する
    '--------------------------------------------------------
    Call csOutputLogTxt(err.number, "(download_check_Ajax.asp):Request.QueryString=" & Request.QueryString, "Error", "tbf200")
    Call csOutputLogTxt(err.number, "(download_check_Ajax.asp):Request.Form=" & Request.Form, "Error", "tbf200")
%>