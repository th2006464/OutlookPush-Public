using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Windows.Forms;
using Microsoft.Win32;

namespace OutlookPush.UI
{
    // Lightweight system-native controls; no webview/runtime or external dependencies.
    internal sealed class ControlCenterPalette
    {
        internal Color Background,Surface,Text,Secondary,Border,Accent,Muted,ButtonBackground,Positive,OnKnob;
        internal static ControlCenterPalette Create()
        {
            if(SystemInformation.HighContrast)return new ControlCenterPalette{
                Background=SystemColors.Window,Surface=SystemColors.Window,Text=SystemColors.WindowText,Secondary=SystemColors.WindowText,
                Border=SystemColors.WindowText,Accent=SystemColors.Highlight,Muted=SystemColors.GrayText,ButtonBackground=SystemColors.Control,
                Positive=SystemColors.WindowText,OnKnob=SystemColors.HighlightText};
            bool dark=false;
            try{using(var key=Registry.CurrentUser.OpenSubKey(@"Software\Microsoft\Windows\CurrentVersion\Themes\Personalize"))dark=(int)(key?.GetValue("AppsUseLightTheme",1)??1)==0;}catch{}
            return dark?new ControlCenterPalette{Background=Color.FromArgb(24,27,32),Surface=Color.FromArgb(37,42,48),Text=Color.FromArgb(242,244,247),
                Secondary=Color.FromArgb(170,179,190),Border=Color.FromArgb(66,73,82),Accent=Color.FromArgb(50,137,217),Muted=Color.FromArgb(92,100,113),ButtonBackground=Color.FromArgb(48,55,63),Positive=Color.FromArgb(111,218,157),OnKnob=Color.White}
                :new ControlCenterPalette{Background=Color.FromArgb(245,246,248),Surface=Color.White,Text=Color.FromArgb(32,39,47),Secondary=Color.FromArgb(94,105,117),
                Border=Color.FromArgb(224,229,235),Accent=Color.FromArgb(0,103,184),Muted=Color.FromArgb(157,166,178),ButtonBackground=Color.FromArgb(237,242,248),Positive=Color.FromArgb(23,125,71),OnKnob=Color.White};
        }
    }

    internal sealed class LiveSwitch : CheckBox
    {
        private readonly ControlCenterPalette _palette;
        internal LiveSwitch(ControlCenterPalette palette,string caption)
        {
            _palette=palette;AutoCheck=false;AutoSize=false;TabStop=true;AccessibleName=caption;AccessibleRole=AccessibleRole.CheckButton;
            Size=new Size(54,32);MinimumSize=new Size(48,30);Anchor=AnchorStyles.Right;Margin=new Padding(8,4,0,4);
            BackColor=palette.Surface;Cursor=Cursors.Hand;SetStyle(ControlStyles.UserPaint|ControlStyles.AllPaintingInWmPaint|ControlStyles.OptimizedDoubleBuffer,true);
        }
        protected override void OnPaint(PaintEventArgs e)
        {
            var g=e.Graphics;g.Clear(BackColor);g.SmoothingMode=SmoothingMode.AntiAlias;
            float scale=DeviceDpi/96f,w=Math.Min(Width-6,44*scale),h=Math.Min(Height-6,25*scale);
            var bounds=new RectangleF((Width-w)/2,(Height-h)/2,w,h);var radius=h/2;
            if(w<=0||h<=0)return;
            using(var path=new GraphicsPath())
            {
                path.AddArc(bounds.X,bounds.Y,h,h,90,180);path.AddArc(bounds.Right-h,bounds.Y,h,h,270,180);path.CloseFigure();
                using(var brush=new SolidBrush(!Enabled?_palette.Border:Checked?_palette.Accent:_palette.Muted))g.FillPath(brush,path);
                var knob=Math.Max(1,h-6*scale);float x=Checked?bounds.Right-knob-3*scale:bounds.X+3*scale;
                using(var brush=new SolidBrush(Enabled?_palette.OnKnob:_palette.Secondary))g.FillEllipse(brush,x,bounds.Y+3*scale,knob,knob);
            }
            if(Focused&&ShowFocusCues)ControlPaint.DrawFocusRectangle(g,Rectangle.Inflate(Rectangle.Round(bounds),2,2),_palette.Accent,BackColor);
        }
        protected override void OnCheckedChanged(EventArgs e){base.OnCheckedChanged(e);Invalidate();}
        protected override void OnEnabledChanged(EventArgs e){base.OnEnabledChanged(e);Invalidate();}
        protected override void OnGotFocus(EventArgs e){base.OnGotFocus(e);Invalidate();}
        protected override void OnLostFocus(EventArgs e){base.OnLostFocus(e);Invalidate();}
    }

    internal sealed class ControlCenterForm : Form
    {
        private readonly Func<ControlCenterState> _getState;
        private readonly Action<ControlFeature> _toggle;
        private readonly ControlCenterPalette _palette=ControlCenterPalette.Create();
        private readonly Dictionary<ControlFeature,LiveSwitch> _switches=new Dictionary<ControlFeature,LiveSwitch>();
        private readonly Dictionary<ControlFeature,Label> _rowStatus=new Dictionary<ControlFeature,Label>();
        private readonly ToolTip _tips=new ToolTip();
        private readonly Timer _timer;
        private readonly Dictionary<string,Font> _fonts=new Dictionary<string,Font>();
        private Image _brandImage;
        private readonly Label _outlookStatus,_lastMail;
        private readonly Button _connection,_update;
        private readonly ContextMenuStrip _more;
        private readonly ToolStripMenuItem _test;
        private bool _handling;

        internal ControlCenterForm(Func<ControlCenterState> getState,Action<ControlFeature> toggle,Action connectInfo,Action rePair,
            Action reconnect,Action testPush,Action settings,Action checkUpdates,Action logFolder)
        {
            _getState=getState;_toggle=toggle;
            Text="Outlook Push · 控制中心";StartPosition=FormStartPosition.CenterScreen;AutoScaleDimensions=new SizeF(96,96);
            AutoScaleMode=AutoScaleMode.Dpi;ClientSize=new Size(540,ControlCenterState.DefaultClientHeight);MinimumSize=new Size(410,350);ShowInTaskbar=false;
            MaximizeBox=false;FormBorderStyle=FormBorderStyle.Sizable;Font=new Font("Microsoft YaHei UI",9.5f);
            BackColor=_palette.Background;ForeColor=_palette.Text;
            try{Icon=AppIcon.Load();}catch{}
            var root=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=3,Padding=new Padding(14,10,14,9),BackColor=_palette.Background};
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent,100));root.RowStyles.Add(new RowStyle(SizeType.AutoSize));Controls.Add(root);

            // Compact header: title and version on a single row.
            var header=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=3,RowCount=1,AutoSize=true,Margin=new Padding(0,0,0,6)};
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,41));header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));header.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var icon=new PictureBox{Size=new Size(30,30),SizeMode=PictureBoxSizeMode.Zoom,Margin=new Padding(2,1,0,1)};
            try{_brandImage=Icon.ToBitmap();icon.Image=_brandImage;}catch{}
            header.Controls.Add(icon,0,0);
            var name=TextLabel("Outlook Push",13,true,_palette.Text);name.Anchor=AnchorStyles.Left;
            header.Controls.Add(name,1,0);
            var version=TextLabel("v"+AppInfo.Version,9,false,_palette.Secondary);version.Anchor=AnchorStyles.Right;header.Controls.Add(version,2,0);root.Controls.Add(header,0,0);

            // Keep scroll as a fallback for exceptionally small/zoomed displays only.
            var scroller=new Panel{Dock=DockStyle.Fill,AutoScroll=true,Margin=Padding.Empty,BackColor=_palette.Background};
            root.Controls.Add(scroller,0,1);
            var column=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=1,Margin=Padding.Empty,Padding=new Padding(0,0,0,2)};
            column.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));scroller.Controls.Add(column);

            var statusCard=Card();var statusRow=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=2,RowCount=1,AutoSize=true,Margin=Padding.Empty};
            statusRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,39));statusRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,61));
            _outlookStatus=TextLabel("Outlook · —",10,true,_palette.Text);_outlookStatus.Anchor=AnchorStyles.Left;
            _lastMail=TextLabel("最后收信：—",8.5f,false,_palette.Secondary);_lastMail.AutoSize=false;_lastMail.AutoEllipsis=true;_lastMail.Height=21;_lastMail.Dock=DockStyle.Fill;
            _lastMail.TextAlign=ContentAlignment.MiddleRight;
            statusRow.Controls.Add(_outlookStatus,0,0);statusRow.Controls.Add(_lastMail,1,0);
            AddRow(statusCard,statusRow);AddRow(column,statusCard);

            var primaryCard=Card();
            foreach(var feature in ControlCenterState.PrimaryFeatures)
            {
                if(primaryCard.RowCount>0)Divider(primaryCard);
                AddRow(primaryCard,SwitchRow(feature,ControlCenterState.Title(feature)));
            }
            AddRow(column,primaryCard);
            var note=TextLabel("开关立即生效，关闭窗口不退出。",8.5f,false,_palette.Secondary);note.Margin=new Padding(4,3,0,1);AddRow(column,note);

            // Low-frequency actions in one native menu, rather than repeated buttons.
            _more=new ContextMenuStrip{ShowImageMargin=false,ShowCheckMargin=false};
            _test=MoreItem("测试消息推送",testPush);_more.Items.Add(_test);
            _more.Items.Add(MoreItem("重新连接 Outlook",reconnect));
            _more.Items.Add(MoreItem("重新配对读取设备",rePair));
            _more.Items.Add(new ToolStripSeparator());_more.Items.Add(MoreItem("查看日志",logFolder));

            // Explicit, equal-width columns: a WinForms flow layout can wrap
            // the last button at high DPI even when there is room across the window.
            var footer=new TableLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,ColumnCount=4,RowCount=1,Margin=new Padding(0,5,0,0)};
            for(int i=0;i<4;i++)footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,25));
            footer.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            _connection=ActionButton("连接信息",connectInfo);
            Button moreButton=null;moreButton=ActionButton("更多",()=>_more.Show(moreButton,new Point(0,moreButton.Height)));
            var advanced=ActionButton("高级设置",settings);_update=ActionButton("检查更新",checkUpdates,true);
            var actions=new[]{_connection,moreButton,advanced,_update};
            for(int i=0;i<actions.Length;i++)
            {
                var b=actions[i];b.AutoSize=false;b.MinimumSize=Size.Empty;b.Height=34;b.Dock=DockStyle.Fill;
                b.Padding=new Padding(0,0,0,0);b.Margin=new Padding(i==0?0:4,2,0,2);footer.Controls.Add(b,i,0);
            }
            root.Controls.Add(footer,0,2);
            _timer=new Timer{Interval=750};_timer.Tick+=(s,e)=>{if(Visible&&!_handling)RefreshState();};_timer.Start();
            Shown+=(s,e)=>{
                root.PerformLayout();column.PerformLayout();
                int extra=Math.Max(0,column.Height-scroller.ClientSize.Height);
                var area=Screen.FromControl(this).WorkingArea;
                if(extra>0)Height+=Math.Min(extra+4,Math.Max(0,area.Height-Height-30));
                ClampToScreen();RefreshState();
            };
            RefreshState();
        }
        private void ClampToScreen()
        {
            var area=Screen.FromControl(this).WorkingArea;
            var preferred=new Size(Math.Min(Width,Math.Max(350,area.Width-30)),Math.Min(Height,Math.Max(350,area.Height-30)));
            if(Size!=preferred){MinimumSize=new Size(Math.Min(MinimumSize.Width,preferred.Width),Math.Min(MinimumSize.Height,preferred.Height));Size=preferred;}
            Location=new Point(Math.Max(area.Left,area.Left+(area.Width-Width)/2),Math.Max(area.Top,area.Top+(area.Height-Height)/2));
        }
        private Label TextLabel(string text,float size,bool bold,Color color)
        {
            return new Label{Text=text,Font=CachedFont(size,bold),ForeColor=color,AutoSize=true,
                Margin=new Padding(0,1,0,1)};
        }
        private Font CachedFont(float size,bool bold)
        {
            string key=size.ToString(System.Globalization.CultureInfo.InvariantCulture)+(bold?"b":"n");
            if(!_fonts.TryGetValue(key,out var font)){font=new Font(Font.FontFamily,size,bold?FontStyle.Bold:FontStyle.Regular);_fonts.Add(key,font);}
            return font;
        }
        private static void AddRow(TableLayoutPanel parent,Control child)
        {
            int row=parent.RowCount;parent.RowCount=row+1;parent.RowStyles.Add(new RowStyle(SizeType.AutoSize));parent.Controls.Add(child,0,row);
        }
        private TableLayoutPanel Card()
        {
            var p=new TableLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=1,
                Padding=new Padding(10,4,10,4),Margin=new Padding(0,0,0,6),BackColor=_palette.Surface,ForeColor=_palette.Text};
            p.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));return p;
        }
        private void Divider(TableLayoutPanel card)
        {AddRow(card,new Panel{BackColor=_palette.Border,Height=1,Dock=DockStyle.Top,Margin=new Padding(0,0,0,0)});}
        private TableLayoutPanel SwitchRow(ControlFeature feature,string title)
        {
            // One line per action, measured using the actual control/font sizes,
            // with a short status tag beside the switch; full guidance is a tooltip.
            var row=new TableLayoutPanel{ColumnCount=3,RowCount=1,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,
                MinimumSize=new Size(0,ControlCenterState.RowHeight),Dock=DockStyle.Top,Margin=new Padding(0,1,0,1),Padding=new Padding(0,3,0,3),BackColor=_palette.Surface};
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            row.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var caption=TextLabel(title,10,false,_palette.Text);caption.Anchor=AnchorStyles.Left;caption.Margin=new Padding(3,2,3,2);
            var hint=TextLabel("",8.5f,false,_palette.Secondary);hint.Anchor=AnchorStyles.Right;hint.Margin=new Padding(2,2,6,2);
            row.Controls.Add(caption,0,0);row.Controls.Add(hint,1,0);_rowStatus.Add(feature,hint);
            var button=new LiveSwitch(_palette,title);button.Margin=new Padding(3,0,0,0);row.Controls.Add(button,2,0);
            button.Anchor=AnchorStyles.Right;_switches.Add(feature,button);_tips.SetToolTip(caption,"");
            button.Click+=(s,e)=>{if(_handling)return;_handling=true;try{_toggle(feature);}finally{_handling=false;if(!IsDisposed)RefreshState();}};
            return row;
        }
        private Button ActionButton(string caption,Action action,bool primary=false)
        {
            var b=new Button{Text=caption,Font=CachedFont(9.5f,false),AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,
                MinimumSize=new Size(88,32),Padding=new Padding(7,2,7,2),Margin=new Padding(0,3,7,3),FlatStyle=FlatStyle.Flat,
                BackColor=primary?_palette.Accent:_palette.ButtonBackground,ForeColor=primary?_palette.OnKnob:_palette.Text,UseVisualStyleBackColor=false};
            b.FlatAppearance.BorderColor=primary?_palette.Accent:_palette.Border;b.Click+=(s,e)=>{if(_handling)return;_handling=true;try{action?.Invoke();}finally{_handling=false;if(!IsDisposed)RefreshState();}};return b;
        }
        private ToolStripMenuItem MoreItem(string title,Action action)
        {
            var item=new ToolStripMenuItem(title);item.Click+=(s,e)=>{
                if(_handling)return;_handling=true;try{action?.Invoke();}finally{_handling=false;if(!IsDisposed)RefreshState();}
            };return item;
        }
        internal void RefreshState()
        {
            if(IsDisposed||_handling)return;
            var s=_getState();
            if(s==null)return;
            _outlookStatus.Text="Outlook · "+(s.OutlookStatus??"未连接");_outlookStatus.ForeColor=s.OutlookConnected?_palette.Positive:_palette.Secondary;
            _lastMail.Text="最后收信："+(s.LastMail??"—");
            foreach(var pair in _switches){var feature=s.Get(pair.Key);pair.Value.Checked=feature.Checked;pair.Value.Enabled=feature.Enabled;
                if(pair.Value.AccessibleDescription!=feature.Hint){pair.Value.AccessibleDescription=feature.Hint;_tips.SetToolTip(pair.Value,feature.Hint);}
                _rowStatus[pair.Key].Text=s.CompactStatus(pair.Key);}
            _connection.Enabled=s.ListenerRunning;_test.Enabled=s.PushEnabled&&s.HasToken;
            _update.Enabled=!s.CheckingUpdates;_update.Text=s.CheckingUpdates?"检查中…":"检查更新";
        }
        protected override void Dispose(bool disposing)
        {
            if(disposing){if(_timer!=null){_timer.Stop();_timer.Dispose();}_more?.Dispose();_tips.Dispose();}
            base.Dispose(disposing);
            if(disposing){_brandImage?.Dispose();_brandImage=null;foreach(var font in _fonts.Values)font.Dispose();_fonts.Clear();}
        }
    }
}
