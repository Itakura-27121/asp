<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="javascript.asp"-->
<%
'************************************************************************
'*  関数名		: kensaku_ipad.asp
'*  版数		: 001
'*  機能概要	: 検索画面を出力(iPad)
'*  備考		:
'*  更新履歴	: 2012/10/22 新規作成 by tamura
'************************************************************************
%>

<%
Function cfSearhTenpo_KensakuHtml(xKigyoCode, xSelectId, xDivIdReturnPage, xKijunbi)
'************************************************************************
'*  関数名		: Sub cfSearhTenpo_KensakuHtml()
'*  版数		: 001
'*  機能概要	: 検索画面を出力(iPad)
'*  引数		: xKigyoCode ： 企業CD
'*				: xSelectId  ： 店舗ID
'*				: xDivIdReturnPage ： スライド表示するdivのID
'*				: xKijunbi ： 基準日
'*  備考		:
'*  更新履歴	: 2012/10/22 新規作成 by tamura
'************************************************************************
	Call asSearchTenpo_JavaScript(xKigyoCode, xSelectId, xDivIdReturnPage, "meisai_ipad.asp", xKijunbi)
%>

<div id="divSearchPage_Tenpo2" class="slide">
    
    <%'ヘッダ部%>
    <div class="global-header">
	    <table align="center" width="500px">
	    <tr>
	        <td align="left">
	            <table>
	            <tr>
	                <td>
	                    <div id="divSearchTenpo_ReturnBtn" style="width:80px; height:48px; position:relative; top:0px; left:0px;">
	                    <canvas id="canvasSearchTenpo_ReturnBtn" width="80px" height="48px"></canvas>
	                    <font id="fontSearchTenpo_ReturnBtn" class="arrowBtn" onclick="cfSearchTenpo_Clear();cfSearchTenpo_Return();">戻　る</font>
	                    <script>
	                    <!--
	                    cfArrowBoxFill("canvasSearchTenpo_ReturnBtn", 80, 48, 16, 4, "left");
	                    cfArrowBoxStroke("canvasSearchTenpo_ReturnBtn", 80, 48, 16, 4, "left", "dimgray");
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
		<div id="divSearchTenpo_KensakuBlock">
			<form name="frmSearchTenpo">
				<table align="center" class="tbl_radius tbl_shadow tbl_border" width="500px">
				<tr class="cell_searchtitle">
				    <td width="100%" colspan="2">
				        店舗検索
				    </td>
				</tr>
				<tr>
				    <td class="cell_header" width="25%">表示件数</td>
				    <td class="cell_field" width="*">
						<table>
						<tr>
							<td width="80px">
								<select id="selSearchTenpo_Kensu" style="width:100%;">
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
							<td width="60px">
								<input id="txtSearchTenpo_CodeFrom" name="txtSearchTenpo_CodeFrom" type="text" pattern="[0-9]*" style="width:100%" maxlength="4" />
							</td>
							<td width="25px" align="center">
								～
							</td>
							<td width="60px">
								<input id="txtSearchTenpo_CodeTo" name="txtSearchTenpo_CodeTo" type="text" pattern="[0-9]*" style="width:100%" maxlength="4" />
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
				            <td width="*"><input id="txtSearchTenpo_Name" name="txtSearchTenpo_Name" type="text" style="width:100%" /></td>
				            <td width="20px" align="center">※</td>
				        </tr>
				        </table>
				    </td>
				</tr>
				<tr class="cell_searchtitle">
				    <td width="100%" colspan="2" align="right" style="padding:5 5 5 5;">
				        <table width="100px" id="tblSearchTenpo_SearchBtn" class="tblSearchBtn" onclick="cfSearchTenpo_BeginSearch(0, 0);">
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
		<div id="divSearchTenpo_MeisaiBlock" style="margin-top:10px;">
			
		</div>
	</div>
	
	<%'通信中画像%>
	<div id="divSearchTenpo_Wait" style="position:absolute; top:360px; display:none;">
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