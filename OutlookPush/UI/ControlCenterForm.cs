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
        private readonly Dictionary<ControlFeature,Label> _hints=new Dictionary<ControlFeature,Label>();
        private readonly Timer _timer;
        private readonly Dictionary<string,Font> _fonts=new Dictionary<string,Font>();
        private Image _brandImage;
        private readonly Label _outlookStatus,_lastMail;
        private readonly Button _connection,_rePair,_test,_update;
        private bool _handling;

        internal ControlCenterForm(Func<ControlCenterState> getState,Action<ControlFeature> toggle,Action connectInfo,Action rePair,
            Action reconnect,Action testPush,Action settings,Action checkUpdates,Action logFolder)
        {
            _getState=getState;_toggle=toggle;
            Text="Outlook Push · 控制中心";StartPosition=FormStartPosition.CenterScreen;AutoScaleDimensions=new SizeF(96,96);
            AutoScaleMode=AutoScaleMode.Dpi;ClientSize=new Size(570,680);MinimumSize=new Size(420,400);ShowInTaskbar=false;
            MaximizeBox=false;FormBorderStyle=FormBorderStyle.Sizable;Font=new Font("Microsoft YaHei UI",9.5f);
            BackColor=_palette.Background;ForeColor=_palette.Text;
            try{Icon=AppIcon.Load();}catch{}
            var root=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=3,Padding=new Padding(18,12,18,10),BackColor=_palette.Background};
            root.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));root.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            root.RowStyles.Add(new RowStyle(SizeType.Percent,100));root.RowStyles.Add(new RowStyle(SizeType.AutoSize));Controls.Add(root);

            var header=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=2,RowCount=1,AutoSize=true,Margin=new Padding(0,0,0,10)};
            header.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute,57));header.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));
            var icon=new PictureBox{Size=new Size(44,44),SizeMode=PictureBoxSizeMode.Zoom,Margin=new Padding(2,3,0,2)};
            try{_brandImage=Icon.ToBitmap();icon.Image=_brandImage;}catch{}
            header.Controls.Add(icon,0,0);
            var headerText=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=1,RowCount=2,AutoSize=true,Margin=Padding.Empty};
            headerText.Controls.Add(TextLabel("Outlook Push",16,true,_palette.Text),0,0);
            headerText.Controls.Add(TextLabel("控制中心  ·  v"+AppInfo.Version,9,false,_palette.Secondary),0,1);
            header.Controls.Add(headerText,1,0);root.Controls.Add(header,0,0);

            var scroller=new Panel{Dock=DockStyle.Fill,AutoScroll=true,Margin=Padding.Empty,BackColor=_palette.Background};
            root.Controls.Add(scroller,0,1);
            var column=new TableLayoutPanel{Dock=DockStyle.Top,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=1,Margin=Padding.Empty,Padding=new Padding(0,0,6,6)};
            column.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));scroller.Controls.Add(column);

            var statusCard=Card();var statusRow=new TableLayoutPanel{Dock=DockStyle.Fill,ColumnCount=2,RowCount=2,AutoSize=true,Margin=Padding.Empty};
            statusRow.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));statusRow.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            _outlookStatus=TextLabel("Outlook · —",11,true,_palette.Text);_lastMail=TextLabel("最后收到邮件：—",9,false,_palette.Secondary);
            statusRow.Controls.Add(_outlookStatus,0,0);statusRow.Controls.Add(_lastMail,0,1);
            var reconnectButton=ActionButton("重新连接",reconnect);statusRow.Controls.Add(reconnectButton,1,0);statusRow.SetRowSpan(reconnectButton,2);
            statusCard.Controls.Add(statusRow,0,0);AddRow(column,statusCard);

            AddRow(column,SectionLabel("邮件通知"));
            var pushCard=Card();AddRow(pushCard,SwitchRow(ControlFeature.Push,"消息推送"));
            var pushActions=ActionBar();_test=ActionButton("测试推送",testPush);pushActions.Controls.Add(_test);AddRow(pushCard,pushActions);AddRow(column,pushCard);

            AddRow(column,SectionLabel("AI 邮件接口"));
            var aiCard=Card();AddRow(aiCard,SwitchRow(ControlFeature.Read,"邮件只读接口"));Divider(aiCard);
            AddRow(aiCard,SwitchRow(ControlFeature.Reply,"远程发送 / 回复"));Divider(aiCard);
            AddRow(aiCard,SwitchRow(ControlFeature.RemotePush,"远程推送管理"));
            var aiActions=ActionBar();_connection=ActionButton("连接信息",connectInfo);_rePair=ActionButton("重新配对",rePair);
            aiActions.Controls.Add(_connection);aiActions.Controls.Add(_rePair);AddRow(aiCard,aiActions);AddRow(column,aiCard);

            AddRow(column,SectionLabel("运行设置"));
            var runCard=Card();AddRow(runCard,SwitchRow(ControlFeature.AutoStart,"开机自动启动"));Divider(runCard);
            AddRow(runCard,SwitchRow(ControlFeature.Guard,"守护进程"));AddRow(column,runCard);
            AddRow(column,TextLabel("开关立即生效。关闭窗口后程序继续在托盘运行。",9,false,_palette.Secondary));

            var footer=new TableLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,ColumnCount=2,RowCount=1,Margin=new Padding(0,10,0,0)};
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));footer.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            var left=ActionBar();left.Controls.Add(ActionButton("高级设置",settings));left.Controls.Add(ActionButton("查看日志",logFolder));footer.Controls.Add(left,0,0);
            var right=ActionBar();_update=ActionButton("检查更新",checkUpdates,true);right.Controls.Add(_update);footer.Controls.Add(right,1,0);
            root.Controls.Add(footer,0,2);
            _timer=new Timer{Interval=750};_timer.Tick+=(s,e)=>{if(Visible&&!_handling)RefreshState();};_timer.Start();
            Shown+=(s,e)=>{ClampToScreen();RefreshState();};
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
        private Label SectionLabel(string text)
        {var l=TextLabel(text,10,true,_palette.Secondary);l.Margin=new Padding(4,10,0,4);return l;}
        private static void AddRow(TableLayoutPanel parent,Control child)
        {
            int row=parent.RowCount;parent.RowCount=row+1;parent.RowStyles.Add(new RowStyle(SizeType.AutoSize));parent.Controls.Add(child,0,row);
        }
        private TableLayoutPanel Card()
        {
            var p=new TableLayoutPanel{Dock=DockStyle.Fill,AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,ColumnCount=1,
                Padding=new Padding(12,7,12,7),Margin=new Padding(0,0,0,3),BackColor=_palette.Surface,ForeColor=_palette.Text};
            p.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));return p;
        }
        private void Divider(TableLayoutPanel card)
        {AddRow(card,new Panel{BackColor=_palette.Border,Height=1,Dock=DockStyle.Top,Margin=new Padding(0,0,0,0)});}
        private TableLayoutPanel SwitchRow(ControlFeature feature,string title)
        {
            var row=new TableLayoutPanel{ColumnCount=2,RowCount=2,Height=51,Dock=DockStyle.Top,Margin=new Padding(0,2,0,2),BackColor=_palette.Surface};
            row.ColumnStyles.Add(new ColumnStyle(SizeType.Percent,100));row.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            row.RowStyles.Add(new RowStyle(SizeType.Percent,50));row.RowStyles.Add(new RowStyle(SizeType.Percent,50));
            var caption=TextLabel(title,10,true,_palette.Text);caption.Anchor=AnchorStyles.Bottom|AnchorStyles.Left;
            var hint=TextLabel("",8.5f,false,_palette.Secondary);hint.AutoSize=false;hint.AutoEllipsis=true;hint.Dock=DockStyle.Fill;
            row.Controls.Add(caption,0,0);row.Controls.Add(hint,0,1);_hints.Add(feature,hint);
            var button=new LiveSwitch(_palette,title);row.Controls.Add(button,1,0);row.SetRowSpan(button,2);
            button.Anchor=AnchorStyles.Right;_switches.Add(feature,button);
            button.Click+=(s,e)=>{if(_handling)return;_handling=true;try{_toggle(feature);}finally{_handling=false;if(!IsDisposed)RefreshState();}};
            return row;
        }
        private static FlowLayoutPanel ActionBar()
        {return new FlowLayoutPanel{AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,Dock=DockStyle.Fill,WrapContents=true,Margin=Padding.Empty,Padding=Padding.Empty};}
        private Button ActionButton(string caption,Action action,bool primary=false)
        {
            var b=new Button{Text=caption,Font=CachedFont(9.5f,false),AutoSize=true,AutoSizeMode=AutoSizeMode.GrowAndShrink,
                MinimumSize=new Size(88,32),Padding=new Padding(7,2,7,2),Margin=new Padding(0,3,7,3),FlatStyle=FlatStyle.Flat,
                BackColor=primary?_palette.Accent:_palette.ButtonBackground,ForeColor=primary?_palette.OnKnob:_palette.Text,UseVisualStyleBackColor=false};
            b.FlatAppearance.BorderColor=primary?_palette.Accent:_palette.Border;b.Click+=(s,e)=>{if(_handling)return;_handling=true;try{action?.Invoke();}finally{_handling=false;if(!IsDisposed)RefreshState();}};return b;
        }
        internal void RefreshState()
        {
            if(IsDisposed||_handling)return;
            var s=_getState();
            if(s==null)return;
            _outlookStatus.Text="Outlook · "+(s.OutlookStatus??"未连接");_outlookStatus.ForeColor=s.OutlookConnected?_palette.Positive:_palette.Secondary;
            _lastMail.Text="最后收到邮件："+(s.LastMail??"—");
            foreach(var pair in _switches){var feature=s.Get(pair.Key);pair.Value.Checked=feature.Checked;pair.Value.Enabled=feature.Enabled;
                pair.Value.AccessibleDescription=feature.Hint;_hints[pair.Key].Text=feature.Hint;}
            _connection.Enabled=s.ListenerRunning;_rePair.Enabled=true;_test.Enabled=s.PushEnabled&&s.HasToken;
            _update.Enabled=!s.CheckingUpdates;_update.Text=s.CheckingUpdates?"检查中…":"检查更新";
        }
        protected override void Dispose(bool disposing)
        {
            if(disposing){if(_timer!=null){_timer.Stop();_timer.Dispose();}}
            base.Dispose(disposing);
            if(disposing){_brandImage?.Dispose();_brandImage=null;foreach(var font in _fonts.Values)font.Dispose();_fonts.Clear();}
        }
    }
}
