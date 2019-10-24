<!-- title.asp Rev 11.7.5 -->
<%
'************************************************************************
'*	ファイル名		: title.asp
'*	機能概要		  : タイトル画面表示
'*	備考			    :
'*	更新履歴		  : Rev 11.7.5  新規作成 by 橋本
'************************************************************************

Sub asMakeTitleHTML()
'************************************************************************
'*  関数名      : sub asMakeTitleHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.5   新規作成 by 橋本
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'************************************************************************
Dim xImgSrc
Dim xImgAlt
    If apStrSearchFlg = "1" Then
        xImgSrc = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA
        xImgAlt = "出力条件を表示します"
    Else
        xImgSrc = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
        xImgAlt = "出力条件を非表示にします"
    End If
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="430px">
			<tr>
				<td>
					<div class="divTitleBox3"><%=P_CON_TITLE%></div>
				</td>
				<% If apIntDefault_ErrCd = "0" Or apIntDefault_ErrCd = SQL_DATA_NONE Or apIntDefault_ErrCd = SQL_DATA_DEL Or apIntDefault_ErrCd = "4" Or apIntDefault_ErrCd = "9" Then %>
				<td class="cell_right">
					<img src="<%=xImgSrc%>" id="imgSearchLayer" name="imgSearchLayer"
					alt="<%=xImgAlt%>"class="img_button" onclick="asjChangeKensakuDisplay();">
				</td>
				<% End If %>
			</tr>
		</table>
	</div>
</div>
<%
End Sub

Sub asMakeTitleHTMLForSmartPhone()
'************************************************************************
'*  関数名      : sub asMakeTitleHTMLForSmartPhone() 
'*  機能概要    : HTML文作成（スマートフォン向け）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 11.7.5   新規作成 by 橋本
'*              : Rev 16.3.25  No.16_006 InputNumber追加対応 by 吉村
'************************************************************************
Dim xImgSrc
Dim xImgAlt
    If apStrSearchFlg = "1" Then
        xImgSrc = G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA
        xImgAlt = "出力条件を表示します"
    Else
        xImgSrc = G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA
        xImgAlt = "出力条件を非表示にします"
    End If
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="100%">
			<tr>
				<td width="80%">
					<div class="divTitleBox3"><%= P_CON_TITLE %></div>
				</td>
				<% If apIntDefault_ErrCd = "0" Or apIntDefault_ErrCd = SQL_DATA_NONE Or apIntDefault_ErrCd = SQL_DATA_DEL Or apIntDefault_ErrCd = "4" Or apIntDefault_ErrCd = "9" Then %>
				<td width="20%">
					<img src="<%=xImgSrc%>" id="imgSearchLayer" name="imgSearchLayer"
					alt="<%=xImgAlt%>" style="cursor:pointer;width:90px" class="img_right" onclick="asjChangeKensakuDisplay();">
				</td>
				<% End If %>
			</tr>
		</table>
	</div>
</div>
<%
End Sub
%>
