<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

Dim apblnTitle_ButtonFlag   '検索条件表示切替ボタンの有無'
Dim apstrTitle_ButtonClass  '検索条件表示切替ボタンのclass'
Dim apstrTitle_TableWidth   'タイトルの幅（検索領域+5pxくらい）
Dim apstrTitle_PdfLinkPath  '説明PDFリンク画像のパス
Dim apstrTitle_PdfLinkTitle '説明PDFリンク画像のタイトル

    apblnTitle_ButtonFlag   = False
    apstrTitle_ButtonClass  = "img_button img_right"
    apstrTitle_TableWidth   = "90%"
    apstrTitle_PdfLinkPath  = ""
    apstrTitle_PdfLinkTitle = ""
    Select Case apintDefault_ShoriMode
        Case P_CON_SHORI_MODE_NYUSHUKKO
            apblnTitle_ButtonFlag   = (apintDefault_ErrCd = 0)
            apstrTitle_TableWidth   = "750px"
            apstrTitle_PdfLinkPath  = P_CON_IMG_BTN_KAITENSU_PDF_LINK
            apstrTitle_PdfLinkTitle = "回転数についての説明"
        Case P_CON_SHORI_MODE_LOSSRATE
            apblnTitle_ButtonFlag   = (apintDefault_ErrCd = 0)
            apstrTitle_TableWidth   = "750px"
            apstrTitle_PdfLinkPath  = P_CON_IMG_BTN_LOSS_PDF_LINK
            apstrTitle_PdfLinkTitle = "ロスについての説明"
        Case P_CON_SHORI_MODE_ZAIKOKAITEN
            apblnTitle_ButtonFlag   = (apintDefault_ErrCd = 0)
            apstrTitle_TableWidth   = "750px"
            apstrTitle_PdfLinkPath  = P_CON_IMG_BTN_ZAIKOKAITENKIKAN_PDF_LINK
            apstrTitle_PdfLinkTitle = "在庫回転期間についての説明"
    End Select
    If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
        apstrTitle_ButtonClass = "img_kensaku_button img_right"
    End If
    
%>

<div class="divTitleBox1">
    <div class="divTitleBox2">
        <% If apblnTitle_ButtonFlag Then %>
        <table width="<% CwStr(apstrTitle_TableWidth) %>" >
        <tr>
            <td>
                <div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
            </td>
            <%If apstrTitle_PdfLinkTitle <> "" Then%>
            <td align="right">
                <img src="<%= apstrTitle_PdfLinkPath%>" id="idPdfHelpLinkBtn" name="imgPdfHelpLinkBtn"
                 class="img_button img_right" style="cursor:pointer;" alt="<%= apstrTitle_PdfLinkTitle%>" title="<%= apstrTitle_PdfLinkTitle%>"
                 onclick="asPopupHelpPDF(<%=apintDefault_ShoriMode%>);">
            </td>
            <%End If%>
            <td align="right">
                <img src="<% CwStr(G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TG) %>" id="idSearchLayer" name="imgSearchLayer"
                 class="<% CwStr(apstrTitle_ButtonClass) %>" style="cursor:pointer;" alt="出力条件変更" title="出力条件変更"
                 onclick="asChangeKensakuDisplay();">
            </td>
        </tr>
        </table>
        <% Else %>
        <div class="divTitleBox3"><% Call csWriteTitle2(apstrTitle, apstrSubTitle, apblnConst_DebugMode) %></div>
        <% End If %>
    </div>
</div>
