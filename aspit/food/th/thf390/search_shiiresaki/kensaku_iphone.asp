<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="javascript.asp"-->
<%
'************************************************************************
'*  関数名		: kensaku_iphone.asp
'*  版数		: 001
'*  機能概要	: 検索画面を出力(iPhone)
'*  備考		:
'*  更新履歴	: 2012/10/22 新規作成 by tamura
'************************************************************************
%>

<%
Function cfSearhShiiresaki_KensakuHtml_iPhone(xKigyoCode, xTenpoCodeId, xSelectId, xDivIdReturnPage, xKijunbi)
'************************************************************************
'*  関数名		: Sub cfSearhShiiresaki_KensakuHtml_iPhone()
'*  版数		: 001
'*  機能概要	: 検索画面を出力(iPhone)
'*  引数		: xKigyoCode		： 企業CD
'*				: xTenpoCodeId		： 店舗ID
'*				: xSelectId			： 仕入先ID
'*				: xDivIdReturnPage  ： スライド表示するdivのID
'*  備考		:
'*  更新履歴	: 2012/10/22 新規作成 by tamura
'************************************************************************
	Call asSearchShiiresaki_JavaScript(xKigyoCode, xTenpoCodeId, xSelectId, xDivIdReturnPage, "meisai_iphone.asp", xKijunbi)
%>

<div id="divSearchPage_Shiiresaki" class="slide">
    
    <%'ヘッダ部%>
    <div class="global-header" width="100%">
	    <table width="100%">
	    <tr>
	        <td align="left">
	            <table>
	            <tr>
	                <td>
	                    <div id="divSearchShiiresaki_ReturnBtn" style="width:63px; height:36px; position:relative; top:0px; left:0px;">
	                    <canvas id="canvasSearchShiiresaki_ReturnBtn" width="63px" height="36px"></canvas>
	                    <font id="fontSearchShiiresaki_ReturnBtn" class="arrowBtn" onclick="cfSearchShiiresaki_Clear();cfSearchShiiresaki_Return();">戻　る</font>
	                    <script>
	                    <!--
	                    cfArrowBoxFill("canvasSearchShiiresaki_ReturnBtn", 63, 36, 9, 4, "left");
	                    cfArrowBoxStroke("canvasSearchShiiresaki_ReturnBtn", 63, 36, 9, 4, "left", "dimgray");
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
				<table class="tbl_radius tbl_shadow tbl_border" width="100%">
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
				        <table id="tblSearchShiiresaki_SearchBtn" width="100px" class="tblSearchBtn" onclick="cfSearchShiiresaki_BeginSearch(0, 0);">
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
	<div id="divSearchShiiresaki_Wait" style="top:100px; height:50%; display:none;">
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