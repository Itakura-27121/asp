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
        Case "1" 'セッション情報クリア
            Session.Abandon()
            'Dim xIdx
            'Dim arrSession()
            'xIdx = 0
            'For Each Key in Session.Contents
            '    Redim Preserve arrSession(xIdx)
            '    arrSession(xIdx) = Key
            '    xIdx = xIdx + 1
            'Next
            'If xIdx > 0 Then
            '    For Each Key in arrSession
            '        Session.Contents.Remove(key)
            '    Next
            'End If
            '再表示
            Response.Redirect("default.asp")
    End Select

%>
<span style="font-weight:bold;font-size:24px;">ASP Session管理</span><br>
<input type="button" value="再表示" onclick="javascript:location.href = 'default.asp';" />

<br><br>

<span style="font-weight:bold;font-size:18px;">Session操作</span>
<table border="1">
<tr>
    <td><input type="button" value="Sessionクリア" onclick="javascript: if (window.confirm('セッションを削除しますがよろしいですか？')) { location.href = 'default.asp?mode=1' };" /></td>
    <td>セッションをクリア</td>
</tr>
</table>

<br><br>

<span style="font-weight:bold;font-size:18px;">Session値</span>
<table border="1">
    <tr>
        <td>SessionID</td>
        <td><%= Session.SessionID%></td>
    </tr>
    <%For Each Key in Session.Contents%>
    <tr>
        <td><%= Key%></td>
        <td><%= Session.Contents(Key)%></td>
    </tr>
    <%Next%>
</table>
