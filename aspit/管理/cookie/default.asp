<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default.asp
'*  機能概要    : 
'*  備考        : 
'*  更新履歴    : Rev 17.12.28 新規作成 by 鈴木
'************************************************************************
    Dim Key

    Select Case Request("mode")
        Case "1" 'クッキー情報クリア
            Response.Clear()
            'For Each Key in Request.Cookies
            '    Response.Cookies(Key).Path = ""
            '    Response.Cookies(Key) = ""
            '    'Response.Cookies(Key).Expires = DateAdd("d", -1, Now())
            'Next
            Dim xIdx
            Dim arrSession()
            xIdx = 0
            For Each Key in Request.Cookies
                Redim Preserve arrSession(xIdx)
                arrSession(xIdx) = Key
                xIdx = xIdx + 1
            Next
            If xIdx > 0 Then
                For Each Key in arrSession
                    Response.Cookies(Key).Path = ""
                    Response.Cookies(Key) = " "
                    Response.Cookies(Key).Expires = DateAdd("d", -1, Now())
                Next
            End If
            '再表示
            Response.Redirect("default.asp")
    End Select

%>
<span style="font-weight:bold;font-size:24px;">Cookie管理</span><br>
<input type="button" value="再表示" onclick="javascript: location.href = 'default.asp';" />

<br><br>

<span style="font-weight:bold;font-size:18px;">Cookie操作</span>
<table border="1">
<tr>
    <td><input type="button" value="Cookieクリア" onclick="javascript: if (window.confirm('クッキーを削除しますがよろしいですか？')) { location.href = 'default.asp?mode=1' };" /></td>
    <td>クッキーをクリア</td>
</tr>
</table>

<br><br>

<span style="font-weight:bold;font-size:18px;">Cookie値</span>
<table border="1">
<%For Each Key in Request.Cookies%>
<tr>
    <td><%= Key%></td>
    <td><%= Request.Cookies(Key)%></td>
</tr>
<%Next%>
</table>
