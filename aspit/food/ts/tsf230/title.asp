<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名  : title.asp
'*  機能概要    : タイトル画面表示
'*  備考        :
'*  更新履歴    : Rev 11.11.4  新規作成 by 吉村
'*              : Rev 15.6.18  定期出力実行履歴、ﾊﾟﾀｰﾝ設定ｽﾃｯﾌﾟ4,5を追加 by 末永
'*              : Rev 22.9.22  V2A9-359 仕訳データダウンロード機能の追加（s-1157） by 吉村
'************************************************************************

Dim apblnTitle_ButtonFlag   '検索条件表示切替ボタンの有無
Dim apstrTitle_TableWidth   'タイトルの幅（検索領域+5pxくらい）
    apstrTitle_TableWidth = "655px"
    
    If xDispMode = "4" And apstrMessage = "" Then
        apblnTitle_ButtonFlag = True
    Else
        apblnTitle_ButtonFlag = False
    End If
%>
<div class="divTitleBox1">
    <div class="divTitleBox2">
        <table width="<% = apstrTitle_TableWidth %>">
        <tr>
            <td>
                <div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnDegugMode) %></div>
            </td>
            <% If apblnTitle_ButtonFlag Then %>
            <td align="right">
                <img src="<% = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TH %>" id="idSearchLayer" name="imgSearchLayer" alt="検索条件を閉じる" title="検索条件を閉じる" style="cursor:pointer;" class="img_button img_right" onclick="asChangeKensakuDisplay();">
            </td>
            <% End If %>
        </tr>
        </table>
    </div>
</div>
