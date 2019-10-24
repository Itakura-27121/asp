<!-- title.asp Rev 12.3.15 -->

<%
'************************************************************************
'*  ファイル名　  : title.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾀｲﾄﾙ画面を表示
'*  備考　　　　　:
'*  更新履歴　　　: 2011/04/27 Ver 001 版数を001とする by 神田
'*  　　　　　　　: 2012/03/15 Ver 12.3.15 新勤怠管理　2次ﾌｪｰｽﾞ対応 by 橋本
'************************************************************************
%>
<div class="divTitleBox1">
	<div class="divTitleBox2">
		<div class="divTitleBox3 clearfix">
			<span class="left">勤怠集計表(従業員)</span>
			<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>" id="idSearchLayer" name="imgSearchLayer" alt="出力条件を非表示にします" style="cursor:pointer;"
				 onclick="asChangeKensakuDisplay();" class="img_right img_button">
		</div>
	</div>
</div>
