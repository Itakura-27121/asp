<!-- titleLayer_html.asp -->
<%
Response.Charset = "Shift_JIS"

Sub asCreateHtml_TitleLayer()
'************************************************************************
'*  関数名      : Sub asCreateHtml_Title()
'*  機能概要    : 明細検索・表示画面のHTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : asTitleSearch_Before
'************************************************************************
%>
<%
'--------------------------------------------------
' 検索条件入力部
'--------------------------------------------------
%>
<div id="idTitleLayer" class="PopupWrapper common_search_background" style="width: 650px; padding:20px; text-align:left;">

<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" alt="閉じる" class="img_button img_right PopupCloser">
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<div class="divTitleBox3">タイトル登録</div>
	</div>
</div><br />
<form name="frmTitleLayer" id="idfrmTitleLayer" action="../tmr270/default.asp" method="POST" target="_self" onsubmit="return false">
<div id="divTitleInput" style="height:auto; width:650px;">
	<table width="100%" class="tbl_radius tbl_shadow tbl_border">
	<colgroup>
		<col width="90px">
		<col width="*">
	</colgroup>
	<tr>
	    <td class="common_search_cell_header">
	        タイトルコード
	    </td>
	    <td class="cell_field">
	        <div id="idDivTitleCode">
	            <input type="text" id="idTitleCode" style="width:50px" maxlength="4"/>
	            <img src="<%= G_CON_IMG_ICON_REQUIRED %>" />
	        </div>
	        <div id="idDivTitleCode_Label">
	            <Label id="idTitleCode_Label" style="margin-left:5px"></Label>
	        </div>
	    </td>
	</tr>
	<tr>
	    <td class="common_search_cell_header">
	        タイトル略称
	    </td>
	    <td class="cell_field">
	        <input type="text" id="idTitleRyaku" style="width:300px" maxlength="30"/>
	        <img src="<%= G_CON_IMG_ICON_REQUIRED %>" />
	    </td>		
	</tr>
	<tr>
	    <td class="common_search_cell_header">
	        タイトル１
	    </td>
	    <td class="cell_field">
	        <input type="text" id="idTitle1" style="width:550px" maxlength="60"/>
	    </td>		
	</tr>
    <tr>
	    <td class="common_search_cell_header">
	        タイトル２
	    </td>
	    <td class="cell_field">
	        <input type="text" id="idTitle2" style="width:550px" maxlength="60"/>
	    </td>		
	</tr>
	</table>
	
	<!-- ﾎﾞﾀﾝ -->	
	<img class="img_right img_button" name="imgCmdTouroku" id="imgCmdTouroku" alt="登録"   src="<%= G_CON_IMG_BTN_SUB_INSERT%>">
	<img class="img_right img_button" name="imgCmdDelete"  id="imgCmdDelete"  alt="削除"   src="<%= G_CON_IMG_BTN_SUB_DELETE%>">
	<img class="img_right img_button" name="imgCmdUpdate"  id="imgCmdUpdate"  alt="更新"   src="<%= G_CON_IMG_BTN_SUB_UPDATE%>">
</form>	
</div>

<%
'--------------------------------------------------
' メッセージ表示部
'--------------------------------------------------
    Call asCreateHtml_Common_Message_L
%>

<%
'--------------------------------------------------
' 明細表示部
'--------------------------------------------------
%>
<div id="divTitleList_L" style="height:auto;">
</div>

<%
End Sub
%>
