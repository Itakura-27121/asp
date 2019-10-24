<!-- Rev 11.7.13 title.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名　: title.asp
'*  機能概要　　: タイトル表示
'*  備考　　　　:
'*  更新履歴　	: Rev 11.7.13 新規作成　by takaki
'*              : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'************************************************************************

sub asTitleHTML()
'************************************************************************
'*  関数名　　	: sub asTitleHTML() 
'*  機能概要　	: HTML文作成（スマートフォン向け）
'*  引数　　　	: 無し
'*  備考　　　	:
'*  更新履歴　　: Rev 11.7.13 新規作成　by takaki
'*              : Rev 19.9.4   No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加(s-893) by 廣瀬
'************************************************************************

%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<table width="75%;">
		<tr>
			<td>
			<div class="divTitleBox3"><%= P_CON_TITLE%></div>
			</td>
        <%  If apintShoriMode = "1" or apintShoriMode = "2" or apstrViewFlg = 1 then %>
			<td>
				<img src="<%=G_CON_IMG_BTN_OPEN_SEARCH_LAYER_TA%>" id="imgSearchLayer" name="imgSearchLayer"
				alt="出力条件を表示します" style="cursor:pointer;" class="img_button "
				onclick="asChangeKensakuDisplay();">
			</td>			
		<%	ElseIf apintErrCd <= 30 and apstrViewFlg <> 1 Then	%>
			<td>
				<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="imgSearchLayer" name="imgSearchLayer"
				alt="出力条件を非表示にします" style="cursor:pointer;" class="img_button "
				onclick="asChangeKensakuDisplay();">
			</td>			
		<%	end if	%>
		</tr>
		</table>
	</div>
</div>
<%
end sub
%>
