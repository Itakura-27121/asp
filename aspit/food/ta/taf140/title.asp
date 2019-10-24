<!-- title.asp Rev 11.7.27 -->
<%
'************************************************************************
'*	ファイル名        : title.asp
'*	機能概要          : タイトル画面表示
'*	備考              :
'*	更新履歴          : Rev 11.7.27  新規作成 by 橋本
'************************************************************************
%>
<div class="divTitleBox1">
  <div class="divTitleBox2">
    <table width="430px">
      <tr>
        <td>
          <div class="divTitleBox3"><%=P_CON_TITLE%></div>
        </td>
        <% If apIntDefault_ErrCd = "0" Or apIntDefault_ErrCd = SQL_DATA_NONE Or apIntDefault_ErrCd = "4" Or apIntDefault_ErrCd = "7"Then %>
        <td class="cell_right">
          <img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TA%>" id="imgSearchLayer" name="imgSearchLayer"
               alt="出力条件を非表示にします"class="img_button" onclick="asjChangeKensakuDisplay();">
        </td>
        <% End If %>
      </tr>
    </table>
  </div>
</div>
