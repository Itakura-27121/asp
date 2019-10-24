<!-- title.asp -->
<%
Response.Charset = "Shift_JIS"

'************************************************************************
'*  ファイル名	: title.asp
'*  機能概要	: 勤怠ポータル（タイトル部）
'*  備考		: 
'*  更新履歴	: Rev 12.9.4 新規作成　by 高木
'*              : Rev 14.10.27 警告詳細選択 追加 by 藤本
'************************************************************************

Dim xTitle

	select case apintPortal_DispMode
	case 1
		xTitle = "勤怠管理環境設定"
	case 3
		xTitle = "勤怠管理環境設定(セキュリティ設定)"
	case 5,6
		xTitle = "勤怠管理環境設定(警告設定)"
	case 7,8
		xTitle = "勤怠管理環境設定(警告詳細設定)"
	case 11
		xTitle = "勤怠管理環境設定(警告詳細選択)"
	end select
%>
	<div class="divTitleBox1">
		<div class="divTitleBox2">
			<div class="divTitleBox3">
			<%= xTitle %>
			</div>
		</div>
	</div>
	<div style="width:655px">
		<% 	select case apintPortal_DispMode %>
		<%  case 11 %>
			<img src="<%=G_CON_IMG_BTN_CLOSE_SEARCH_LAYER_TB%>" id="idSearchLayer" alt="出力条件を非表示にします" class="img_right img_button">
		<%  end select %>
	<div>
