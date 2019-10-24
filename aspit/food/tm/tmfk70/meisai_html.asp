<!-- meisai_html.asp -->
<%
Response.Charset = "Shift_JIS"


Sub asCreateHtml_Meisai()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Meisai()
'*  機能概要    : 簡単ログオン明細画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.9.14 新規作成 by 力久
'************************************************************************
    Dim xIdx
    Dim xDispString
    Dim xKuValue
    Dim objBookmarkEncoder
    Dim xPaddingleftValue
    Dim xWordSize
    
    Const X_CON_COL_EASY_LOGON_MENU_NO = 0
    Const X_CON_COL_EASY_LOGON_LINK_URL = 1
    Const X_CON_COL_EASY_LOGON_TITLE = 2
        
    '・企業CD、ユーザIDをエンコード
    Set objBookmarkEncoder = New BookmarkEncoder
    If objBookmarkEncoder.Encode(aplngLogonKigyoCd, apstrLogonUserId) Then
        xKuValue = objBookmarkEncoder.KuValue
    End If


    xDispString = "画面の簡単ログオン設定を行うには、こちら　⇒　"

        
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        xPaddingleftValue = 25
        xWordSize = "25.5"
    Else    
        xPaddingleftValue = 0
        xWordSize = "13.3px;"
    End If

%>

<%
'--------------------------------------------------
' 明細部
'--------------------------------------------------
%>
<% If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then%>
    <div style="height:60px;"></div>
<% End If%>
<form id="frmMeisai" name="frmMeisai">
<div id="divMeisai" class="" style="height:auto; width:500px;padding-left:<%cwStr(xPaddingleftValue)%>px;">

    <table width="100%" class="tbl_radius tbl_shadow tbl_border">
    <tr>
        <td class = "common_search_cell_header cell_center">
            <span style="font-size:<%cwStr(xWordSize)%>">対応メニュー</span>
        </td>
    </tr>
<%
    For xIdx = 0 to apMeisaiDBResult.RecordCnt - 1
%>
    <tr>
        <td class="cell_field" nowrap>
            <span style="font-size:<%cwStr(xWordSize)%>"><%cwStr(apMeisaiDBResult.RecordTbl(X_CON_COL_EASY_LOGON_TITLE, xIdx)) %><%cwStr(xDispString)%></span>
            <span style="font-size:<%cwStr(xWordSize)%>" class="forLinkText" onclick="asLinkPage('<%cwStr(apMeisaiDBResult.RecordTbl(X_CON_COL_EASY_LOGON_LINK_URL, xIdx)) %>', '<% cwStr(xKuValue) %>');"><%cwStr(apMeisaiDBResult.RecordTbl(X_CON_COL_EASY_LOGON_TITLE, xIdx)) %></span>
        </td>
    </tr>
<%
    Next
%>    
    </table>
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
</div>
</form>

<form id="frmPageMove" name="frmPageMove" method="get">

    <input type="hidden" id="hidEncodeValue" name="ku"/>

</form>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
Call asCreateHtml_Common_Message
%>

<%
End Sub
%>