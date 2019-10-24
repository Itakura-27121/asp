<table width="100%">
<tr>
    <td width="5px">
    </td>
    <td align="left">
        <table>
        <tr>
            <td>
                <div id="divArrowBtnTop" style="width:58px; height:36px; position:relative; top:0px; left:0px;">
					<canvas id="canvasArrowBtnTop" width="80px" height="36px"></canvas>
					<font class="arrowBtn" onclick="if(afConfirmChangePage()){frmBackTop.submit();}">トップ</font>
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
					<font class="arrowBtn" onclick="if(afConfirmChangePage()){frmBackMenu.submit();}">メニュー</font>
					<script>
					<!--
					cfArrowBoxFill("canvasArrowBtnMenu", 90, 36, 9, 4, "left");
					cfArrowBoxStroke("canvasArrowBtnMenu", 90, 36, 9, 4, "left", "dimgray");
					-->
					</script>
                </div>
            </td>
            <td>
                <div id="divArrowBtnBack" style="width:60px; height:36px; position:relative; top:0px; left:0px;" >
					<canvas id="canvasArrowBtnBack" width="60px" height="36px"></canvas>
					<font class="arrowBtn" onclick="if(afConfirmChangePage()){document.frmBackKensaku.submit();}">戻　る</font>
					<script>
					<!--
					cfArrowBoxFill("canvasArrowBtnBack", 60, 36, 9, 4, "left");
					cfArrowBoxStroke("canvasArrowBtnBack", 60, 36, 9, 4, "left", "dimgray");
					-->
					</script>
                </div>
            </td>
        </tr>
        </table>
    </td>
    <td align="right">
        <table width="80px" id="imgUpdate" class="tblSubmitBtn" onclick="Update();" align="right">
            <tr><td nowrap align="center">更　新</td></tr>
        </table>
    </td>
    <td width="5px">
    </td>
</tr>
</table>
