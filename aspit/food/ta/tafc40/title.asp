<!-- title.asp -->
<%
'************************************************************************
'*  ファイル名　　: title.asp
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rev 18.1.23 No.17_084 売上日報、金種入力対応(s-812) 新規作成 by 吉村み
'************************************************************************
Dim xImgClass
Dim xstrTableWidth   'タイトルの幅

    If cfEqDeviceType(G_CON_DEVICE_PC) Then
        xstrTableWidth = "670px"
    ElseIf cfEqDeviceType(G_CON_DEVICE_TABLET) Then
        xstrTableWidth = "740px"
    Else
        xstrTableWidth = "170px"
    End If
%>
<div class="divTitleBox1">
    <div class="divTitleBox2">
        <table width="100%;">
        <tr>
            <td>
                <div class="divTitleBox3" style="width:<%cwStr(xstrTableWidth)%>;"><% Call csWriteTitle3(P_CON_TITLE, apstrSubTitle, False) %></div>
            </td>
            <td align="right">
                <img src="<% cwStr(G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA) %>" id="imgSearchLayer" name="imgSearchLayer"
                 class="img_button img_right" alt="検索条件を閉じる" title="検索条件を閉じる"
                 onclick="asClickSearchLayerButton();">
            </td>
        </tr>
        </table>
    </div>
</div>