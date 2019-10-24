<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox/include.asp"-->
<!--#INCLUDE FILE="../ggr120/common_vbscript.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : sanshoAjax_disp.asp
'*  機能概要    : 参照日付取得のajax処理
'*  備考        : 
'*  更新履歴    : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) 新規作成　by 江崎
'************************************************************************
Dim aplngSelCdList
Dim apIndex
Dim apintOutKbn

Dim apstrSanshoDay
Dim apstrKiten

'システム日付
Dim apstrSysDate

    'セッションチェック
	If cfSessionChk Then 
		'DB接続
		Call cfConnectDatabase()

        '------------------
        '  メイン処理
        '------------------
		Call asMain()

		'DB切断
		Call cfCloseDatabase()
	End If
   
Sub asMain()
'************************************************************************
'*  ファイル名  : asMain
'*  機能概要    : メイン処理
'*  備考        : 
'*  更新履歴    : Rev 16.5.23  [No.16_011] 検索条件制御(売上一部機能) 新規作成　by 江崎
'************************************************************************
Dim xResult

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    apintOutKbn           = Request("intOutKbn")
    aplngSelCdList        = Request("lngselCdList")
    apstrKiten            = Request("strKiten")

    'システム日付取得
    apstrSysDate = Left(cfSetDatetime(), 10)

    '企業で最新の参照日付を取得
    xResult = afGetSanshoKikanByKigyo(apintOutKbn, aplngSelCdList, apstrKiten, apstrSanshoDay)
    If xResult = SQL_NG Then
        Response.End()
    End If

    '--------------------------------------------------------
    ' 結果JSON作成
    '--------------------------------------------------------
    Dim xstrSanshoString
    Dim xstrOptionsHtml

    xstrOptionsHtml = ""
    xstrSanshoString = ""
    If xResult = SQL_SUCCESS Then
        xstrSanshoString = "<table align='left'>" & _
                           "<font color='red'><strong>" & apstrSanshoDay & "以降のデータが参照可能です。</strong></font>" & _
                           "</table>"
    End If

    For apIndex = CLng(Left(apstrSanshoDay, 4)) To CLng(Left(apstrSysDate, 4))
        xstrOptionsHtml = xstrOptionsHtml & "<option value='" & apIndex & "'>" & apIndex & "</option>"
    Next

    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

%>
{
 "strSanshoString"   : "<% = xstrSanshoString %>"
,"strSanshoDay"      : "<% = apstrSanshoDay %>"
,"strOptionsHtml"    : "<% = xstrOptionsHtml %>"
}
<%
End Sub
%>