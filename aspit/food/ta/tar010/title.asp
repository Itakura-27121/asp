<!-- title.asp Rev 11.6.16 -->

<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 11.6.16
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: Rer 11.6.16 新規作成 by T.Yamamura
'************************************************************************
Dim xImgClass
Dim xTblWidth
	If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) Then
		'SmartPhone
		xImgClass = "img_kensaku_button"
		xTblWidth = "100%;"
	Else
		'通常
		xImgClass = "img_button"
		xTblWidth = "810px;"		
	End If
	
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="100%">
		<tr>
			<td>
				<div class="divTitleBox3">売上日報</div>
			</td>
			<td align="right">
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;"
				 class="<%= xImgClass %> img_right" onclick="asChangeKensakuDisplay();">
			</td>
		</tr>
		</table>
	</div>
</div>
