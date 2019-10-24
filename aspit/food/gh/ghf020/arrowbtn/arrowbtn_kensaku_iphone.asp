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
                <div id="divArrowBtnTop" style="width:58px; height:36px; position:relative; top:0px; left:0px;">
                <canvas id="canvasArrowBtnTop" width="80px" height="36px"></canvas>
                <font class="arrowBtn" onclick="if(afAskEnd()){frmBackTop.submit();}">トップ</font>
                <script>
                <!--
                cfArrowBoxFill("canvasArrowBtnTop", 70, 36, 9, 4, "left");
                cfArrowBoxStroke("canvasArrowBtnTop", 70, 36, 9, 4, "left", "dimgray");
                -->
                </script>
                </div>
            </td>
            <td>
                <div id="divArrowBtnMenu" style="width:70px; height:36px; position:relative; top:0px; left:0px;">
                <canvas id="canvasArrowBtnMenu" width="85px" height="36px"></canvas>
                <font class="arrowBtn" onclick="if(afAskEnd()){frmBackMenu.submit();}">メニュー</font>
                <script>
                <!--
                <%If agReturnForm <> "" Then%>
                cfArrowBoxFill("canvasArrowBtnMenu", 90, 36, 9, 4, "left");
                cfArrowBoxStroke("canvasArrowBtnMenu", 90, 36, 9, 4, "left", "dimgray");
                <%Else%>
                cfArrowBoxFill("canvasArrowBtnMenu", 75, 36, 9, 4, "left");
                cfArrowBoxStroke("canvasArrowBtnMenu", 75, 36, 9, 4, "left", "dimgray");
                <%End If%>
                -->
                </script>
                </div>
            </td>
            <%If agReturnForm <> "" Then%>
            <td>
                <div id="divArrowBtnBack" style="width:60px; height:36px; position:relative; top:0px; left:0px;" >
                <canvas id="canvasArrowBtnBack" width="60px" height="36px"></canvas>
                <font class="arrowBtn" onclick="if(afAskEnd()){document.<%= agReturnForm%>.submit();}">戻　る</font>
                <script>
                <!--
                cfArrowBoxFill("canvasArrowBtnBack", 60, 36, 9, 4, "left");
                cfArrowBoxStroke("canvasArrowBtnBack", 60, 36, 9, 4, "left", "dimgray");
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
