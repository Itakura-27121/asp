<%@ Language=VBScript %>
<% Option Explicit %>
<!-- ajax_multidevice.asp -->
<%
Response.Charset = "Shift_JIS"
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common/javacheck.asp"-->
<!--#INCLUDE FILE="../../../food/common/javascript.asp"-->
<!--#INCLUDE FILE="../../../food/common/format.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../../food/common/svfAccessor.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名: ajax_multidevice.asp
'*  機能概要　: ajaxサーバー側処理
'*  備考　　　:
'*  更新履歴　: Rev.11.12.2 新規作成 by 田坂
'*  　　　　　: Rev.12.6.15  出力パターンの追加、受注内容の画面表示 by 神田
'*            : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
%>
<div id="header">
<%
	Select Case cfGetDeviceTypeWithoutOS
	Case G_CON_DEVICE_TABLET
		Select Case Cint(Request("Phase"))
		Case P_CON_PHASE_COMMAND1
			Call asCreateCommand1_Tablet
		Case P_CON_PHASE_COMMAND2
			Call asCreateCommand2_Tablet
		End Select
	Case G_CON_DEVICE_SMARTPHONE
		Select Case Cint(Request("Phase"))
		Case P_CON_PHASE_COMMAND1
			Call asCreateCommand1_SmartPhone
		Case P_CON_PHASE_COMMAND2
			Call asCreateCommand2_SmartPhone
		End Select
	End Select
%>
</div>
<%

'************************************************************************
'*  関数名		: asCreateCommand1_Tablet
'*  機能概要	: コマンドボタン生成(トップ、メニュー)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.12.2 新規作成 by 田坂
'************************************************************************
Sub asCreateCommand1_Tablet()
%>		<%'☆☆☆コマンド部☆☆☆☆%>
		<script type="text/javascript" src="../../common/javascript/tablet.js"></script>
		<header class="global-header">
			<table height="100%" width="100%" valign="middle">
			<tr>
				<td align="left">
					<table>
					<tr>
						<td>
							<div id="divCloseBtn" style="; width:70px; height:48px; position:relative; top:0px; left:0px;">
								<canvas id="cvsTopBtn" width="90px" height="48px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()){frmLogin.submit();}">トップ</font>
								<script type="text/javascript">
								<!--
									cfArrowBoxFill("cvsTopBtn", 90, 48, 16, 4, "left");
									cfArrowBoxStroke("cvsTopBtn", 90, 48, 16, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
						<td>
							<div id="divCloseBtn2" style=";width:95px; height:48px; position:relative; top:0px; left:0px;">
								<canvas id="cvsMenuBtn" width="95px" height="48px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()){frmMenu.submit();}">メニュー</font>
								<script type="text/javascript">
								<!--
									cfArrowBoxFill("cvsMenuBtn", 94, 48, 16, 4, "left");
									cfArrowBoxStroke("cvsMenuBtn", 94, 48, 16, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
					</tr>
					</table>
				<td>
			<tr>
			</table>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>
		</header>
<%
End Sub

'************************************************************************
'*  関数名		: asCreateCommand2_Tablet
'*  機能概要	: コマンドボタン生成(トップ、メニュー、戻る)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.12.2 新規作成 by 田坂
'************************************************************************
Sub asCreateCommand2_Tablet()
%>		<%'☆☆☆コマンド部☆☆☆☆%>
		<script type="text/javascript" src="../../common/javascript/tablet.js"></script>
		<header class="global-header">
			<table height="100%" width="100%" valign="middle">
			<tr>
				<td align="left">
					<table>
					<tr>
						<td>
							<div id="divCloseBtn" style="; width:70px; height:48px; position:relative; top:0px; left:0px;">
								<canvas id="cvsTopBtn" width="90px" height="48px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()==true){document.frmLogin.submit();}">トップ</font>
								<script type="text/javascript">
								<!--
									cfArrowBoxFill("cvsTopBtn", 90, 48, 16, 4, "left");
									cfArrowBoxStroke("cvsTopBtn", 90, 48, 16, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
						<td>
							<div id="divCloseBtn2" style=";width:90px; height:48px; position:relative; top:0px; left:0px;">
								<canvas id="cvsMenuBtn" width="110px" height="48px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()==true){document.frmMenu.submit();}">メニュー</font>
								<script type="text/javascript">
								<!--
									cfArrowBoxFill("cvsMenuBtn", 110, 48, 16, 4, "left");
									cfArrowBoxStroke("cvsMenuBtn", 110, 48, 16, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
						<td>
							<div id="divBackBtn" style="width:80px; height:48px; position:relative; top:0px; left:0px;">
								<canvas id="cvsBackBtn" width="80px" height="48px"></canvas>
								<font class="arrowBtn">戻　る</font>
								<script type="text/javascript">
								<!--
									cfArrowBoxFill("cvsBackBtn", 80, 48, 16, 4, "left");
									cfArrowBoxStroke("cvsBackBtn", 80, 48, 16, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
					</tr>
					</table>
				<td>
				<td width="100px" align="right">
					<table width="100px" class="tblSubmitBtn" align="right" id="imgTenpobetu" onclick="" style="display:none;">
						<tr><td nowrap align="center">店舗別受注状況</td></tr>
					</table>
				</td>
				<td width="100px" align="right">
					<table width="100px" class="tblSubmitBtn" align="right" id="imgJuchuNaiyou" onclick="" style="display:none;">
						<tr><td nowrap align="center">受注内容表示</td></tr>
					</table>
				</td>
			<tr>
			</table>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>
		</header>
<script type="text/javascript">
$(function () {
	//------------------------------------------------
	// 戻る押下時処理
	//------------------------------------------------
	asjCreateCommand();
})
</script>
<%
End Sub

'************************************************************************
'*  関数名		: asCreateCommand1_SmartPhone
'*  機能概要	: コマンドボタン生成(トップ、メニュー)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.12.2 新規作成 by 田坂
'************************************************************************
Sub asCreateCommand1_SmartPhone()
%>		<%'☆☆☆コマンド部☆☆☆☆%>
		<script type="text/javascript" src="../../common/javascript/tablet.js"></script>
		<header class="global-header">
			<table height="100%" width="100%" valign="middle">
			<tr>
				<td align="left">
					<table>
					<tr>
						<td>
							<div id="divCloseBtn" style="; width:58px; height:36px; position:relative; top:0px; left:0px;">
								<canvas id="cvsTopBtn" width="80px" height="36px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()){frmLogin.submit();}">トップ</font>
								<script>
								<!--
									cfArrowBoxFill("cvsTopBtn", 70, 36, 9, 4, "left");
									cfArrowBoxStroke("cvsTopBtn", 70, 36, 9, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
						<td>
							<div id="divCloseBtn2" style=";width:75px; height:36px; position:relative; top:0px; left:0px;">
								<canvas id="cvsMenuBtn" width="75px" height="36px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()){frmMenu.submit();}">メニュー</font>
								<script>
								<!--
									cfArrowBoxFill("cvsMenuBtn", 74, 36, 9, 4, "left");
									cfArrowBoxStroke("cvsMenuBtn", 74, 36, 9, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
					</tr>
					</table>
				<td>
			<tr>
			</table>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>
		</header>
<%
End Sub

'************************************************************************
'*  関数名		: asCreateCommand2_SmartPhone
'*  機能概要	: コマンドボタン生成(トップ、メニュー、戻る)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴	: Rev 11.12.2 新規作成 by 田坂
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'************************************************************************
Sub asCreateCommand2_SmartPhone()
%>		<%'☆☆☆コマンド部☆☆☆☆%>
		<script type="text/javascript" src="../../common/javascript/tablet.js"></script>
		<header class="global-header">
			<table height="100%" width="100%" valign="middle" id="idTblSmartPhoneCommand">
			<tr>
				<td align="left" valign="top">
					<table id="idMenuButtonTable">
					<tr>
						<td>
							<div id="divCloseBtn" style="; width:58px; height:36px; position:relative; top:0px; left:0px;">
								<canvas id="cvsTopBtn" width="80px" height="36px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()==true){document.frmLogin.submit();}">トップ</font>
								<script>
								<!--
									cfArrowBoxFill("cvsTopBtn", 70, 36, 9, 4, "left");
									cfArrowBoxStroke("cvsTopBtn", 70, 36, 9, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
						<td>
							<div id="divCloseBtn2" style=";width:70px; height:36px; position:relative; top:0px; left:0px;">
								<canvas id="cvsMenuBtn" width="85px" height="36px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()==true){document.frmMenu.submit();}">メニュー</font>
								<script>
								<!--
									cfArrowBoxFill("cvsMenuBtn", 85, 36, 9, 4, "left");
									cfArrowBoxStroke("cvsMenuBtn", 85, 36, 9, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
						<td>
							<div id="divBackBtn" style="width:65px; height:36px; position:relative; top:0px; left:0px;">
								<canvas id="cvsBackBtn" width="65px" height="36px"></canvas>
								<font class="arrowBtn">戻　る</font>
								<script>
								<!--
									cfArrowBoxFill("cvsBackBtn", 65, 36, 9, 4, "left");
									cfArrowBoxStroke("cvsBackBtn", 65, 36, 9, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
					</tr>
					</table>
				</td>
				<td width="100px" align="right" valign="top">
					<table width="100px" class="tblSubmitBtn" align="right" id="imgTenpobetu" onclick="" style="display:none; margin-bottom:5px;">
						<tr><td nowrap align="center">店舗別受注状況</td></tr>
					</table>
					<table width="100px" class="tblSubmitBtn" align="right" id="imgJuchuNaiyou" onclick="" style="display:none;">
						<tr><td nowrap align="center">受注内容表示</td></tr>
					</table>
				</td>
			<tr>
			</table>
			<br />
			
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>
		</header>
<script type="text/javascript">
$(function () {
	//------------------------------------------------
	// 戻る押下時処理
	//------------------------------------------------
	asjCreateCommand();

})
</script>
<%
End Sub
%>
<script type="text/javascript">
function asjCreateCommand(){
	$("#divBackBtn").click(function () {
		//コマンド部生成
		$("#iddivCommand").html('');
		$("#iddivCommand").load("ajax_multidevice.asp"
		, {
			Phase               : <%= P_CON_PHASE_COMMAND1 %>
		}
		, function (text, status, request) {
		});

		//検索条件表示
		$("#divKensaku").show();

		//明細部クリア
		$("#divMeisai").html("");
		$("#divMeisaiForPDF").html("");
		$("#divMeisaiForJuchuNaiyo").html("");
		if ($("#divMeisaiForMessage").length){
			$("#divMeisaiForMessage").html("");
		}
	});
}
</script>