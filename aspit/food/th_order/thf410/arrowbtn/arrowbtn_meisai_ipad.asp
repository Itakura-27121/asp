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
                <canvas id="canvasArrowBtnMenu" width="102px" height="48px"></canvas>
                <span class="arrowBtn" onclick="if(afConfirmChangePage()){frmBackMenu.submit();}">メニュー</span>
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
    <td align="center">
        <table id="commandHead">
            <tr>
				<td nowrap width="20px" class="cell_field_teiryofixed_ipad">
					&nbsp;
				</td>
				<td nowrap align="center">
					<span style="color:white;">&nbsp;定量<br>(固定)</span>
				</td>
				<td nowrap width="20px" class="cell_field_teiryohacchu_ipad">
					&nbsp;
				</td>
				<td nowrap align="center">
					<span style="color:white;">&nbsp;定量<br>(売上連動)</span>
				</td>
				<td nowrap width="20px" class="cell_field2_head_1">
					&nbsp
				</td>
				<td nowrap align="center">
					<span style="color:white;">&nbsp;使用量<br>予測</span>
				</td>
				<td nowrap>
					&nbsp;
				</td>
				<td nowrap>
					<input type="button" name="warning" style="font-size:14pt;width:60px;height:50px;color:blue;background-color:#b3b3b3;vertical-align:middle;" onclick="afChangeMeisaiSearch(<%=P_CON_MEISAI_SEARCH_KBN_TANAOROSIMI%>);" value="W">
				</td>
				<td nowrap>
					&nbsp;
				</td>
				<td nowrap>
					<input name="siyosumainasu" type="button" style="font-size:14pt;width:60px;height:50px;color:red;background-color:#b3b3b3;vertical-align:middle;" onclick="afChangeMeisaiSearch(<%=P_CON_MEISAI_SEARCH_KBN_MIKENPIN_SIYOSUMAINASU%>);" value="E">
				</td>
				<td nowrap>
					&nbsp;
				</td>
				<td nowrap>
					<input name="zenken" type="button" style="font-size:11pt;width:60px;height:50px;color:black;background-color:#b3b3b3;vertical-align:middle;" onclick="afChangeMeisaiSearch(<%=P_CON_MEISAI_SEARCH_KBN_HACHUTEISEI%>);" value="訂正&#13;&#10;表示">
				</td>
				<td nowrap>
					&nbsp;
				</td>
				<td nowrap>
					<input name="zenken" type="button" style="font-size:11pt;width:60px;height:50px;color:black;background-color:#b3b3b3;vertical-align:middle;" onclick="afChangeMeisaiSearch(<%=P_CON_MEISAI_SEARCH_KBN_ALL%>);" value="全件">
				</td>
				<td nowrap>
					&nbsp;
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
