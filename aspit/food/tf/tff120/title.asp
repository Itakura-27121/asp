<!-- title.asp Rev 12.12.19 -->
<%
'************************************************************************
'*	ファイル名        : title.asp
'*	機能概要          : タイトル画面表示
'*	備考              :
'*	更新履歴          : Rev 12.12.19  新規作成 by 井上
'************************************************************************
%>
<div class="divTitleBox1">
  <div class="divTitleBox2">
    <table width="430px">
      <tr>
        <td>
          <div class="divTitleBox3"><%=P_CON_TITLE%></div>
        </td>
        <% If apIntDefault_ErrCd = "0" Or apIntDefault_ErrCd = "3" Or apIntDefault_ErrCd = "4" Or _
              apIntDefault_ErrCd = "5" Or (apIntDefault_ErrCd = "99" And apStrPhase = P_CON_UPDATE) Then %>
        <td class="cell_right">
          <img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TF%>" id="imgSearchLayer" name="imgSearchLayer"
               alt="出力条件を非表示にします"class="img_button" onclick="asjChangeKensakuDisplay();">
        </td>
        <% End If %>
      </tr>
    </table>
  </div>
</div>
