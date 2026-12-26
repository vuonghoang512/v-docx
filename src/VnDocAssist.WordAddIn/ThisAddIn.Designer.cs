namespace VnDocAssist.WordAddIn
{
    [global::Microsoft.VisualStudio.Tools.Applications.Runtime.StartupObjectAttribute(0)]
    [global::System.Security.Permissions.PermissionSetAttribute(global::System.Security.Permissions.SecurityAction.Demand, Name = "FullTrust")]
    public sealed partial class ThisAddIn : global::Microsoft.Office.Tools.AddInBase
    {
        internal global::Microsoft.Office.Interop.Word.Application Application;

        internal global::Microsoft.Office.Tools.CustomTaskPaneCollection CustomTaskPanes;

        [global::System.Diagnostics.DebuggerNonUserCodeAttribute()]
        [global::System.ComponentModel.EditorBrowsableAttribute(global::System.ComponentModel.EditorBrowsableState.Never)]
        public ThisAddIn(global::Microsoft.Office.Tools.Word.ApplicationFactory factory, global::System.IServiceProvider serviceProvider)
            : base(factory, serviceProvider, "AddIn", "ThisAddIn")
        {
            Globals.Factory = factory;
        }

        [global::System.Diagnostics.DebuggerNonUserCodeAttribute()]
        [global::System.ComponentModel.EditorBrowsableAttribute(global::System.ComponentModel.EditorBrowsableState.Never)]
        protected override void Initialize()
        {
            base.Initialize();
            this.Application = this.GetHostItem<global::Microsoft.Office.Interop.Word.Application>(typeof(global::Microsoft.Office.Interop.Word.Application), "Application");
            Globals.ThisAddIn = this;
            global::System.Windows.Forms.Application.EnableVisualStyles();
            this.InitializeControls();
            this.InternalStartup();
            this.BeginInit();
            if (this.CustomTaskPanes != null)
            {
                this.CustomTaskPanes.BeginInit();
            }
        }

        [global::System.Diagnostics.DebuggerNonUserCodeAttribute()]
        [global::System.ComponentModel.EditorBrowsableAttribute(global::System.ComponentModel.EditorBrowsableState.Never)]
        private void InitializeControls()
        {
            this.CustomTaskPanes = Globals.Factory.CreateCustomTaskPaneCollection(null, null, "CustomTaskPanes", "CustomTaskPanes", this);
        }

        [global::System.Diagnostics.DebuggerNonUserCodeAttribute()]
        [global::System.ComponentModel.EditorBrowsableAttribute(global::System.ComponentModel.EditorBrowsableState.Never)]
        protected override void FinishInitialization()
        {
            this.OnStartup();
        }

        [global::System.Diagnostics.DebuggerNonUserCodeAttribute()]
        [global::System.ComponentModel.EditorBrowsableAttribute(global::System.ComponentModel.EditorBrowsableState.Never)]
        protected override void InitializeDataBindings()
        {
            this.EndInit();
            if (this.CustomTaskPanes != null)
            {
                this.CustomTaskPanes.EndInit();
            }
        }
    }

    [global::System.Diagnostics.DebuggerNonUserCodeAttribute()]
    [global::System.ComponentModel.EditorBrowsableAttribute(global::System.ComponentModel.EditorBrowsableState.Never)]
    internal sealed partial class Globals
    {
        private static ThisAddIn _thisAddIn;

        private static global::Microsoft.Office.Tools.Word.ApplicationFactory _factory;

        private Globals()
        {
        }

        internal static ThisAddIn ThisAddIn
        {
            get
            {
                return _thisAddIn;
            }
            set
            {
                if (_thisAddIn == null)
                {
                    _thisAddIn = value;
                }
            }
        }

        internal static global::Microsoft.Office.Tools.Word.ApplicationFactory Factory
        {
            get
            {
                return _factory;
            }
            set
            {
                if (_factory == null)
                {
                    _factory = value;
                }
            }
        }
    }
}
