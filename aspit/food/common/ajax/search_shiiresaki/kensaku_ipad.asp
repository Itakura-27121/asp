<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="javascript.asp"-->
<%
'************************************************************************
'*  ???W???[????	: kensaku_iphone.asp
'*  ?A??			: 001
'*  ?@?\?T?v		: ???o?a?E?d?i?￢
'*  ?o?l			:
'*  ?X?V???d		: 2011/03/17 Ver 001 ?V?K?i?￢ by ?e?O
'************************************************************************
%>

<%
Function cfSearhShiiresaki_KensakuHtml(xKigyoCode, xTenpoCodeId, xSelectId, xDivIdReturnPage)
'************************************************************************
'*  ?O????		: Function cfSearhShiiresaki_KensakuHtml()
'*  ?A??		: 001
'*  ?@?\?T?v	: ?X?U???o?a?E?IHTML?d?i?￢
'*  ?o??		: xKigyoCode      ?F?e?A?R?[?h
'*				: xTenpoCodeId    :店舗コードをvalueに持つ部品のID
'*				: xSelectId       ?F?X?U???o?IID
'*				: xDivIdReturnPage?F?s?e?a?y?[?W?IDivId
'*  ?s?e?l		: ?X?U???o?a?E?IHTML
'*  ?o?l		:
'*  ?X?V???d	: 2011/03/17 Ver 001 ?V?K?i?￢ by ?e?O
'************************************************************************
	Call asSearchShiiresaki_JavaScript(xKigyoCode, xTenpoCodeId, xSelectId, xDivIdReturnPage, "meisai_ipad.asp")
%>

<div id="divSearchPage_Shiiresaki" class="slide">
    
    <%'ヘッダ部%>
    <div class="global-header">
	    <table align="center" width="500px">
	    <tr>
	        <td align="left">
	            <table>
	            <tr>
	                <td>
	                    <div id="divSearchShiiresaki_ReturnBtn" style="width:80px; height:48px; position:relative; top:0px; left:0px;">
	                    <canvas id="canvasSearchShiiresaki_ReturnBtn" width="80px" height="48px"></canvas>
	                    <font id="fontSearchShiiresaki_ReturnBtn" class="arrowBtn" onclick="cfSearchShiiresaki_Clear();cfSearchShiiresaki_Return();">戻　る</font>
	                    <script>
	                    <!--
	                    cfArrowBoxFill("canvasSearchShiiresaki_ReturnBtn", 80, 48, 16, 4, "left");
	                    cfArrowBoxStroke("canvasSearchShiiresaki_ReturnBtn", 80, 48, 16, 4, "left", "dimgray");
	                    -->
	                    </script>
	                    </div>
	                </td>
	            </tr>
	            </table>
	        </td>
	    </tr>
	    </table>
	</div>
	
	<%'メイン部%>
	<div class="global-main">
		
		<%'検索部%>
		<div id="divSearchShiiresaki_KensakuBlock">
			<form name="frmSearchShiiresaki">
				<table align="center" class="tbl_radius tbl_shadow tbl_border" width="500px">
				<tr class="cell_searchtitle">
				    <td width="100%" colspan="2">
				        仕入先検索
				    </td>
				</tr>
				<tr>
				    <td class="cell_header" width="25%">表示件数</td>
				    <td class="cell_field" width="*">
						<table>
						<tr>
							<td width="80px">
								<select id="selSearchShiiresaki_Kensu" style="width:100%;">
								    <option value="5">5</option>
								    <option value="10" selected>10</option>
								    <option value="20">20</option>
								    <option value="50">50</option>
								</select>
							</td>
							<td width="25px" align="center">
								件
							</td>
						</tr>
						</table>
				    </td>
				</tr>
				<tr>
				    <td class="cell_header">コード</td>
				    <td class="cell_field">
						<table>
						<tr>
							<td width="120px">
								<input id="txtSearchShiiresaki_CodeFrom" name="txtSearchShiiresaki_CodeFrom" type="text" pattern="[0-9]*" style="width:100%" maxlength="8" />
							</td>
							<td width="25px" align="center">
								～
							</td>
							<td width="120px">
								<input id="txtSearchShiiresaki_CodeTo" name="txtSearchShiiresaki_CodeTo" type="text" pattern="[0-9]*" style="width:100%" maxlength="8" />
							</td>
						</tr>
						</table>
				    </td>
				</tr>
				<tr>
				    <td class="cell_header">略称</td>
				    <td class="cell_field">
				        <table width="100%">
				        <tr>
				            <td width="20px" align="center">※</td>
				            <td width="*"><input id="txtSearchShiiresaki_Name" name="txtSearchShiiresaki_Name" type="text" style="width:100%" /></td>
				            <td width="20px" align="center">※</td>
				        </tr>
				        </table>
				    </td>
				</tr>
				<tr class="cell_searchtitle">
				    <td width="100%" colspan="2" align="right" style="padding:5 5 5 5;">
				        <table width="100px" id="tblSearchShiiresaki_SearchBtn" class="tblSearchBtn" onclick="cfSearchShiiresaki_BeginSearch(0, 0);">
				        <tr>
				            <td><img src="../../common/ajax/images/megane.png"></td>
				            <td>検　索</td>
				        </tr>
				        </table>
				    </td>
				</tr>
				</table>
			</form>
		</div>
		
		<%'明細部%>
		<div id="divSearchShiiresaki_MeisaiBlock" style="margin-top:10px;">
			
		</div>
	</div>
	
	<%'通信中画像%>
	<div id="divSearchShiiresaki_Wait" style="position:absolute; top:360px; display:none;">
		<table width="100%">
		<tr>
			<td>
				<table class="tbl_radius tbl_border" align="center">
				<tr>
					<td style="padding:10px; background: white;">
						<img src="../../common/ajax/images/wait.gif" style="width:30px;height:30px;">
					</td>
				</tr>
				</table>
			</td>
		</tr>
		</table>
	</div>
	
</div>
<%
End Function
%>