<table width="100%">
<tr>
    <td width="5px">
    </td>
    <td align="left">
        <table>
        <tr>
            <td>
                <div id="divArrowBtnTop" style="width:70px; height:48px; position:relative; top:0px; left:0px;">
					<canvas id="canvasArrowBtnTop" width="100px" height="48px"></canvas>
					<font class="arrowBtn" onclick="if(afConfirmChangePage()){frmBackTop.submit();}">トップ</font>
					<script>
					<!--
					cfArrowBoxFill("canvasArrowBtnTop", 90, 48, 16, 4, "left");
					cfArrowBoxStroke("canvasArrowBtnTop", 90, 48, 16, 4, "left", "dimgray");
					-->
					</script>
                </div>
            </td>
            <td>
                <div id="divArrowBtnMenu" style="width:83px; height:48px; position:relative; top:0px; left:0px;">
					<canvas id="canvasArrowBtnMenu" width="100px" height="48px"></canvas>
					<font class="arrowBtn" onclick="if(afConfirmChangePage()){frmBackMenu.submit();}">メニュー</font>
					<script>
					<!--
					cfArrowBoxFill("canvasArrowBtnMenu", 110, 48, 16, 4, "left");
					cfArrowBoxStroke("canvasArrowBtnMenu", 110, 48, 16, 4, "left", "dimgray");
					-->
					</script>
                </div>
            </td>
            <td>
                <div id="divArrowBtnBack" style="width:80px; height:48px; position:relative; top:0px; left:0px;" >
					<canvas id="canvasArrowBtnBack" width="80px" height="48px"></canvas>
					<font class="arrowBtn" onclick="if(afConfirmChangePage()){document.frmBackKensaku.submit();}">戻　る</font>
					<script>
					<!--
					cfArrowBoxFill("canvasArrowBtnBack", 80, 48, 16, 4, "left");
					cfArrowBoxStroke("canvasArrowBtnBack", 80, 48, 16, 4, "left", "dimgray");
					-->
					</script>
                </div>
            </td>
        </tr>
        </table>
    </td>
    <td align="right">
        <table width="80px" class="tblSubmitBtn" onclick="Update();" align="right">
            <tr><td nowrap align="center">更　新</td></tr>
        </table>
    </td>
    <td width="5px">
    </td>
</tr>
</table>
