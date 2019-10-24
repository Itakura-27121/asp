<%
	Dim agReturnForm
	Dim agTitle
	
	agTitle = ""
	agReturnForm = ""
	Select Case CInt(agDispPhase)
		Case 0
			agTitle = "発注入力"
			agReturnForm = "frmBackHacchujokyo"
		Case 1
			agTitle = "発注入力"
			agReturnForm = "frmBackHacchujokyo"
		Case 2
			agTitle = "食材別発注入力"
			If Request("hidFlgGhf010") = "1" Then
				'発注条件設定経由の場合、戻るボタン表示
				agReturnForm = "frmBackHacchuShitei"
			End If
	End Select
%>
<script Language="JavaScript">
<!--
//プログラム終了確認
function afAskEnd()
{
	<% csAskEnd agTitle %>
	return true;
}
-->
</script>
<table width="100%" height="100%">
<tr>
    <td align="left">
        <table>
        <tr>
            <td>
                <div id="divArrowBtnTop" style="width:70px; height:48px; position:relative; top:0px; left:0px;">
                <canvas id="canvasArrowBtnTop" width="100px" height="48px"></canvas>
                <font class="arrowBtn" onclick="if(afAskEnd()){frmBackTop.submit();}">トップ</font>
                <script>
                <!--
                cfArrowBoxFill("canvasArrowBtnTop", 90, 48, 16, 4, "left");
                cfArrowBoxStroke("canvasArrowBtnTop", 90, 48, 16, 4, "left", "dimgray");
                -->
                </script>
                </div>
            </td>
            <td>
                <div id="divArrowBtnMenu" style="width:85px; height:48px; position:relative; top:0px; left:0px;">
                <canvas id="canvasArrowBtnMenu" width="105px" height="48px"></canvas>
                <font class="arrowBtn" onclick="if(afAskEnd()){frmBackMenu.submit();}">メニュー</font>
                <script>
                <!--
                <%If agReturnForm <> "" Then%>
                cfArrowBoxFill("canvasArrowBtnMenu", 110, 48, 16, 4, "left");
                cfArrowBoxStroke("canvasArrowBtnMenu", 110, 48, 16, 4, "left", "dimgray");
                <%Else%>
                cfArrowBoxFill("canvasArrowBtnMenu", 95, 48, 16, 4, "left");
                cfArrowBoxStroke("canvasArrowBtnMenu", 95, 48, 16, 4, "left", "dimgray");
                <%End If%>
                -->
                </script>
                </div>
            </td>
            <%If agReturnForm <> "" Then%>
            <td>
                <div id="divArrowBtnBack" style="width:80px; height:48px; position:relative; top:0px; left:0px;" >
                <canvas id="canvasArrowBtnBack" width="80px" height="48px"></canvas>
                <font class="arrowBtn" onclick="if(afAskEnd()){document.<%= agReturnForm%>.submit();}">戻　る</font>
                <script>
                <!--
                cfArrowBoxFill("canvasArrowBtnBack", 80, 48, 16, 4, "left");
                cfArrowBoxStroke("canvasArrowBtnBack", 80, 48, 16, 4, "left", "dimgray");
                -->
                </script>
                </div>
            </td>
            <%End If%>
        </tr>
        </table>
    </td>
</tr>
</table>
