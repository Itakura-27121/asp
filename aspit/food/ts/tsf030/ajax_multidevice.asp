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
<!--#INCLUDE FILE="../../../food/common_t/vbs_multidevice.asp"-->

<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf030/const.asp"-->
<!--#INCLUDE FILE="../tsf030/default_vbs.asp"-->
<%
'************************************************************************
'*  ファイル名  : ajax_multidevice.asp
'*  機能概要    : ajaxサーバー側処理
'*  備考        :
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.1.5   データ出力処理追加 by 末永
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng by 吉村
'************************************************************************
	
	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfValidateSessionConnection()) Then
		Response.End
	End If
	
	Select Case cfGetDeviceTypeWithoutOS
	Case G_CON_DEVICE_TABLET
		Select Case CLng(Request("Phase"))
		Case P_CON_PHASE_COMMAND1
			Call asCreateCommand1_Tablet
		Case P_CON_PHASE_COMMAND2
			Call asCreateCommand2_Tablet
		Case P_CON_PHASE_COMMAND3
			Call asCreateCommand3_Tablet
		End Select
	Case G_CON_DEVICE_SMARTPHONE
		Select Case CLng(Request("Phase"))
		Case P_CON_PHASE_COMMAND1
			Call asCreateCommand1_SmartPhone
		Case P_CON_PHASE_COMMAND2
			Call asCreateCommand2_SmartPhone
		Case P_CON_PHASE_COMMAND3
			Call asCreateCommand3_SmartPhone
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
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
Sub asCreateCommand1_Tablet()
%>		<%'☆☆☆コマンド部☆☆☆☆%>
<div id="header1">
		<script type="text/javascript" src="../../common/javascript/tablet.js"></script>
		<header class="global-header">
			<table height="100%" width="100%" valign="middle">
			<tr>
				<td align="left" valign="top">
					<table>
					<tr>
						<td>
							<div id="divCloseBtn" style="width:70px; height:48px; position:relative; top:0px; left:0px;">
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
							<div id="divCloseBtn2" style="width:95px; height:48px; position:relative; top:0px; left:0px;">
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
				</td>
			</tr>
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
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
Sub asCreateCommand2_Tablet()
%>		<%'☆☆☆コマンド部☆☆☆☆%>
<div id="Header">
		<script type="text/javascript" src="../../common/javascript/tablet.js"></script>
		<header class="global-header">
			<table height="100%" width="100%" valign="middle">
			<tr>
				<td align="left" valign="top">
					<table>
					<tr>
						<td>
							<div id="divCloseBtn" style="width:70px; height:48px; position:relative; top:0px; left:0px;">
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
							<div id="divCloseBtn2" style="width:83px; height:48px; position:relative; top:0px; left:0px;">
								<canvas id="cvsMenuBtn" width="100px" height="48px"></canvas>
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
				</td>
			</tr>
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
'*  関数名      : asCreateCommand3_Tablet
'*  機能概要    : コマンドボタン生成(トップ、メニュー、戻る、検品)
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 14.1.6   新規作成 by 内田
'*              : Rev 15.1.5   データ出力処理追加 by 末永
'*              : Rev 15.9.29  No.15_050 エラー検知、操作ログ取得 新API対応・CInt→CLng by 吉村
'************************************************************************
Sub asCreateCommand3_Tablet()
%>		<%'☆☆☆コマンド部☆☆☆☆%>
<div id="Header">
		<script type="text/javascript" src="../../common/javascript/tablet.js"></script>
		<header class="global-header">
			<table height="100%" width="100%" valign="middle">
			<tr>
				<td align="left" valign="top">
					<table>
					<tr>
						<td>
							<div id="divCloseBtn" style="width:70px; height:48px; position:relative; top:0px; left:0px;">
								<canvas id="cvsTopBtn" width="90px" height="48px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()==true){if(afCheckKenpinShitei()==true){document.frmLogin.submit();}}">トップ</font>
								<script type="text/javascript">
								<!--
								    cfArrowBoxFill("cvsTopBtn", 90, 48, 16, 4, "left");
								    cfArrowBoxStroke("cvsTopBtn", 90, 48, 16, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
						<td>
							<div id="divCloseBtn2" style="width:83px; height:48px; position:relative; top:0px; left:0px;">
								<canvas id="cvsMenuBtn" width="100px" height="48px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()==true){if(afCheckKenpinShitei()==true){document.frmMenu.submit();}}">メニュー</font>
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
				</td>
				<%If CLng(Request("intDataButtonFlg")) = 1 Then %>				
				<td style="width:160px;" align="right" valign="top">
					<input type="button" class="btnDataOutput" value="データ出力" onclick="asExeDataOutput(this);" style="width:150px;" id="idCmdDataOutput" name="CmdDataOutput">
				</td>						
				<%End If %>
		        <td style="width:160px;" align="right" valign="top">
			        <input type="button" class="btnSubmit" value="検　品" onclick="asExeKenpin(this);" style="width:150px;" id="idCmdKenpin" name="imgCmdKenpin">
		        </td>
		        <td style="width:10px;">&nbsp;</td>
			</tr>
			</table>
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>
		</header>
<script type="text/javascript">
$(function() {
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
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
Sub asCreateCommand1_SmartPhone()
%>		<%'☆☆☆コマンド部☆☆☆☆%>
<div id="Header1">
		<script type="text/javascript" src="../../common/javascript/tablet.js"></script>
		<header class="global-header">
			<table height="100%" width="100%" valign="middle">
			<tr>
				<td align="left" valign="top">
					<table>
					<tr>
						<td>
							<div id="divCloseBtn" style="width:58px; height:36px; position:relative; top:0px; left:0px;">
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
							<div id="divCloseBtn2" style="width:75px; height:36px; position:relative; top:0px; left:0px;">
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
				</td>
			</tr>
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
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'************************************************************************
Sub asCreateCommand2_SmartPhone()
%>		<%'☆☆☆コマンド部☆☆☆☆%>
<div id="Header">
		<script type="text/javascript" src="../../common/javascript/tablet.js"></script>
		<header class="global-header">
			<table height="100%" width="100%" valign="middle" id="idTblSmartPhoneCommand">
			<tr>
				<td align="left" valign="top">
					<table>
					<tr>
						<td>
							<div id="divCloseBtn" style=" width:58px; height:36px; position:relative; top:0px; left:0px;">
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
							<div id="divCloseBtn2" style="width:70px; height:36px; position:relative; top:0px; left:0px;">
								<canvas id="cvsMenuBtn" width="85px" height="36px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()==true){document.frmMenu.submit();}">メニュー</font>
								<script>
								<!--
									cfArrowBoxFill("cvsMenuBtn", 90, 36, 9, 4, "left");
									cfArrowBoxStroke("cvsMenuBtn", 90, 36, 9, 4, "left", "black");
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
			</tr>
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

'************************************************************************
'*  関数名		: asCreateCommand3_SmartPhone
'*  機能概要	: コマンドボタン生成(トップ、メニュー、戻る、新規登録ボタン)
'*  引数		: 無し
'*  備考		: 
'*  更新履歴　  : Rev.14.1.6 新規作成 by 内田
'*				: Rev 15.1.5 データ出力処理追加 by 末永
'************************************************************************
Sub asCreateCommand3_SmartPhone()
%>		<%'☆☆☆コマンド部☆☆☆☆%>
<div id="Header">
		<script type="text/javascript" src="../../common/javascript/tablet.js"></script>
		<header class="global-header">
			<table height="100%" width="100%" valign="middle" id="idTblSmartPhoneCommand">
			<tr>
				<td align="left" valign="top">
					<table>
					<tr>
						<td>
							<div id="divCloseBtn" style=" width:58px; height:36px; position:relative; top:0px; left:0px;">
								<canvas id="cvsTopBtn" width="80px" height="36px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()==true){if(afCheckKenpinShitei()==true){document.frmLogin.submit();}}">トップ</font>
								<script>
								<!--
								    cfArrowBoxFill("cvsTopBtn", 70, 36, 9, 4, "left");
								    cfArrowBoxStroke("cvsTopBtn", 70, 36, 9, 4, "left", "black");
								-->
								</script>
							</div>
						</td>
						<td>
							<div id="divCloseBtn2" style="width:70px; height:36px; position:relative; top:0px; left:0px;">
								<canvas id="cvsMenuBtn" width="85px" height="36px"></canvas>
								<font class="arrowBtn" onclick="if(afAskEnd()==true){if(afCheckKenpinShitei()==true){document.frmMenu.submit();}}">メニュー</font>
								<script>
								<!--
								    cfArrowBoxFill("cvsMenuBtn", 90, 36, 9, 4, "left");
								    cfArrowBoxStroke("cvsMenuBtn", 90, 36, 9, 4, "left", "black");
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

		        <td style="width:100px;" align="right" valign="top">
			        <input type="button" class="btnSubmit" value="検　品" onclick="asExeKenpin(this);" style="width:90px;" id="idCmdKenpin" name="imgCmdKenpin"/>
		        </td>
		        <td style="width:10px;">&nbsp;</td>
			</tr>
			</table>
			
			<!--ﾒﾆｭｰ画面に戻る-->
			<form action="../../menu/default.asp?hidMenuType=<% = Session("WK_ComType") %>" method="POST" name="frmMenu" target="_parent"></form>
			<!--ﾛｸﾞｲﾝID入力画面に戻る-->
			<form action="<% = Application("Food_To_Portal") %>" method="POST" name="frmLogin" target="_parent" onsubmit="return false;"></form>
		</header>
<script type="text/javascript">
    $(function() {
        //------------------------------------------------
        // 戻る押下時処理
        //------------------------------------------------
        asjCreateCommand();

    })
</script>
<%
End Sub
%>
<script type="text/javascript"><%'2015/09/30吉村MEMO・本来ここにJavascript処理を書くのは不適切。meisai_jsの初期処理＆コールバック処理で良いはず。'%>
function asjCreateCommand(){
	$("#divBackBtn").click(function () {

	    //検品指定済み明細チェック
        if(afCheckKenpinShitei() == false){
            return;
        }

        $("#wrapper").css("padding-top", "0px");
		//コマンド部生成
        $("#iddivCommand").html("");
        csAspitLoad({
             selector   : "#iddivCommand"
            ,name       : "asjCreateCommand"
            ,url        : "../tsf030/ajax_multidevice.asp"
            ,data       : {Phase : <%= P_CON_PHASE_COMMAND1 %>}
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
        }); //Ajax後処理無し

		//検索条件表示
		$("#divKensaku").show();

		//明細部クリア
		$("#divMeisai").html("");
		if ($("#spanJyokenMessage").length){
			$("#spanJyokenMessage").html("");
		}
	});
}
</script>