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
					<span class="arrowBtn" onclick="if(afConfirmChangePage()){frmBackTop.submit();}">トップ</span>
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
					<span class="arrowBtn" onclick="if(afConfirmChangePage()){frmBackMenu.submit();}">メニュー</span>
					<script>
					<!--
					cfArrowBoxFill("canvasArrowBtnMenu", 110, 48, 16, 4, "left");
					cfArrowBoxStroke("canvasArrowBtnMenu", 110, 48, 16, 4, "left", "dimgray");
					-->
					</script>
		        </div>
		    </td>
		    <td id="idDivTdNoupdateBtnBack">
		        <div id="divArrowBtnBack" style="width:80px; height:48px; position:relative; top:0px; left:0px;" >
					<canvas id="canvasArrowBtnBack" width="80px" height="48px"></canvas>
					<span class="arrowBtn" onclick="if(afConfirmChangePage()){document.frmBackKensaku.submit();}">戻　る</span>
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
</tr>
</table>
