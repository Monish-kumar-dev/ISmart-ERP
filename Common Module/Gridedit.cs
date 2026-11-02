using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace SWOT_MFG
{
    public class DataGridViewEx : DataGridView
    {

        public DataGridViewEx()
            : base()
        {
            //set the edit mode to "on enter" so that when a cell gains focus 
            //it automatically enters editing mode
            //this.EditMode = DataGridViewEditMode.EditOnEnter;
        }

        protected override bool ProcessDataGridViewKey(KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                return this.ProcessRightKey(e.KeyData);
            }
            return base.ProcessDataGridViewKey(e);
        }


      

        protected override bool ProcessDialogKey(Keys keyData)
        {
            Keys key = (keyData & Keys.KeyCode);

            //if (key == Keys.Enter)
            //{
            //    return this.ProcessRightKey(keyData);
            //}
            //return base.ProcessDialogKey(keyData);

            //if the key pressed is "return" then tell the datagridview to move to the next cell
            if (keyData == Keys.Enter)
            {

                //base.OnKeyDown(new KeyEventArgs(keyData));
                MoveToNextCell();
                return true;
            }
            else if (keyData == Keys.F1)
            {
                base.OnKeyDown(new KeyEventArgs(keyData));
                return true;
            }

            else if (keyData == Keys.F6)
            {
                base.OnKeyDown(new KeyEventArgs(keyData));
                return true;
            }

            else

                return base.ProcessDialogKey(keyData);
        }

        /// <summary>
        /// this function moves the focus to the next cell
        /// </summary>
        public void MoveToNextCell()
        {
            int CurrentColumn, CurrentRow;

            //get the current indicies of the cell
            CurrentColumn = this.CurrentCell.ColumnIndex;
            CurrentRow = this.CurrentCell.RowIndex;

            //if cell is at the end move it to the first cell of the next row
            //other with move it to the next cell
            if (CurrentColumn == this.Columns.Count - 1 && CurrentRow != this.Rows.Count - 1)
            {
                base.ProcessDataGridViewKey(new KeyEventArgs(Keys.Home));
                base.ProcessDataGridViewKey(new KeyEventArgs(Keys.Down));
            }
            else
                base.ProcessDataGridViewKey(new KeyEventArgs(Keys.Right));

        }

        public bool EditingControlWantsInputKey(Keys key, bool dataGridViewWantsInputKey)
        {

            switch (key & Keys.KeyCode)
            {
                case Keys.Left:
                case Keys.Up:
                case Keys.Down:
                case Keys.Right:
                case Keys.Home:
                case Keys.End:
                case Keys.PageDown:
                case Keys.PageUp:
                    return true;
                default:
                    return !dataGridViewWantsInputKey;
            }

        }

        /* Text Box Upper Case */



        public class DataGridViewUpperCaseTextBoxColumn : DataGridViewTextBoxColumn
        {

            public DataGridViewUpperCaseTextBoxColumn()

                : base()
            {

                CellTemplate = new DataGridViewUpperCaseTextBoxCell();

            }

        }

        public class DataGridViewUpperCaseTextBoxCell : DataGridViewTextBoxCell
        {

            public DataGridViewUpperCaseTextBoxCell()

                : base()
            {

            }



                public override Type EditType
                {

                    get
                    {

                        return typeof(DataGridViewUpperCaseTextBoxEditingControl);

                    }

                }

                public class DataGridViewUpperCaseTextBoxEditingControl : DataGridViewTextBoxEditingControl

                {

                    public DataGridViewUpperCaseTextBoxEditingControl() : base()

                    {

                        this.CharacterCasing = CharacterCasing.Upper;

                    }

                }

        }








    }

// Time Class  //


    public partial class Time : DataGridViewColumn
    {
        public class TimeColumn : DataGridViewColumn
        {
            public TimeColumn()
                : base(new TimeCell())
            {
            }

            public override DataGridViewCell CellTemplate
            {
                get
                {
                    return base.CellTemplate;
                }
                set
                {
                    // Ensure that the cell used for the template is a CalendarCell.
                    if (value != null &&
                        !value.GetType().IsAssignableFrom(typeof(TimeCell)))
                    {
                        throw new InvalidCastException("Must be a TimeCell");
                    }
                    base.CellTemplate = value;
                }
            }
        }

        public class TimeCell : DataGridViewTextBoxCell
        {

            public TimeCell()
                : base()
            {
                // Use the short date format.
                this.Style.Format = "t";
            }

            public override void InitializeEditingControl(int rowIndex, object
                initialFormattedValue, DataGridViewCellStyle dataGridViewCellStyle)
            {
                // Set the value of the editing control to the current cell value.
                base.InitializeEditingControl(rowIndex, initialFormattedValue,
                    dataGridViewCellStyle);
                TimeEditingControl ctl =
                    DataGridView.EditingControl as TimeEditingControl;
                // Use the default row value when Value property is null.
                if (this.Value == null)
                {
                    ctl.Value = Convert.ToDateTime(Convert.ToDateTime(DateTime.Now).ToString("dd/MM/yyyy") + " 00:00:00");
                }
                else
                {
                    ctl.Value = Convert.ToDateTime(Convert.ToDateTime(DateTime.Now).ToString("dd/MM/yyyy") + " 00:00:00");
                }
            }

            public override Type EditType
            {
                get
                {
                    // Return the type of the editing control that CalendarCell uses.
                    return typeof(TimeEditingControl);
                }
            }

            public override Type ValueType
            {
                get
                {
                    // Return the type of the value that CalendarCell contains.

                    return typeof(DateTime);
                }
            }

            //public override object DefaultNewRowValue
            //{
            //    //get
            //    //{
            //    //    // Use the current date and time as the default value.
            //    //    return DateTime.Now;
            //    //}
            //}
        }

        class TimeEditingControl : DateTimePicker, IDataGridViewEditingControl
        {
            DataGridView dataGridView;
            private bool valueChanged = true;
            int rowIndex;

            public TimeEditingControl()
            {
                this.Format = DateTimePickerFormat.Time;
                this.ShowUpDown = true;  // replace the timepicker calendar drop down with a up down scroller
            }

            // Implements the IDataGridViewEditingControl.EditingControlFormattedValue 
            // property.
            public object EditingControlFormattedValue
            {
                get
                {
                    return this.Value.ToShortTimeString();
                }
                set
                {
                    if (value is String)
                    {
                        try
                        {
                            // This will throw an exception of the string is 
                            // null, empty, or not in the format of a date.
                            this.Value = Convert.ToDateTime(Convert.ToDateTime(DateTime.Now).ToString("dd/MM/yyyy") + " 00:00:00");
                        }
                        catch
                        {
                            // In the case of an exception, just use the 
                            // default value so we're not left with a null
                            // value.

                            this.Value = Convert.ToDateTime(Convert.ToDateTime(DateTime.Now).ToString("dd/MM/yyyy") + " 00:00:00"); ;
                            
                        }
                    }
                }
            }

            // Implements the 
            // IDataGridViewEditingControl.GetEditingControlFormattedValue method.
            public object GetEditingControlFormattedValue(
                DataGridViewDataErrorContexts context)
            {
                return EditingControlFormattedValue;
            }

            // Implements the 
            // IDataGridViewEditingControl.ApplyCellStyleToEditingControl method.
            public void ApplyCellStyleToEditingControl(
                DataGridViewCellStyle dataGridViewCellStyle)
            {
                this.Font = dataGridViewCellStyle.Font;
                this.CalendarForeColor = dataGridViewCellStyle.ForeColor;
                this.CalendarMonthBackground = dataGridViewCellStyle.BackColor;
            }

            // Implements the IDataGridViewEditingControl.EditingControlRowIndex 
            // property.
            public int EditingControlRowIndex
            {
                get
                {
                    return rowIndex;
                }
                set
                {
                    rowIndex = value;
                }
            }

            // Implements the IDataGridViewEditingControl.EditingControlWantsInputKey 
            // method.
            public bool EditingControlWantsInputKey(
                Keys key, bool dataGridViewWantsInputKey)
            {
                // Let the DateTimePicker handle the keys listed.
                switch (key & Keys.KeyCode)
                {
                    case Keys.Left:
                    case Keys.Up:
                    case Keys.Down:
                    case Keys.Right:
                    case Keys.Home:
                    case Keys.End:
                    case Keys.PageDown:
                    case Keys.PageUp:
                        return true;
                    default:
                        return !dataGridViewWantsInputKey;
                }
            }

            // Implements the IDataGridViewEditingControl.PrepareEditingControlForEdit 
            // method.
            public void PrepareEditingControlForEdit(bool selectAll)
            {
                // No preparation needs to be done.
            }

            // Implements the IDataGridViewEditingControl
            // .RepositionEditingControlOnValueChange property.
            public bool RepositionEditingControlOnValueChange
            {
                get
                {
                    return true;
                }
            }

            // Implements the IDataGridViewEditingControl
            // .EditingControlDataGridView property.
            public DataGridView EditingControlDataGridView
            {
                get
                {
                    return dataGridView;
                }
                set
                {
                    dataGridView = value;
                }
            }

            // Implements the IDataGridViewEditingControl
            // .EditingControlValueChanged property.
            public bool EditingControlValueChanged
            {
                get
                {
                    return valueChanged;
                }
                set
                {
                    valueChanged = value;
                }
            }

            // Implements the IDataGridViewEditingControl
            // .EditingPanelCursor property.
            public Cursor EditingPanelCursor
            {
                get
                {
                    return base.Cursor;
                }
            }

            protected override void OnValueChanged(EventArgs eventargs)
            {
                // Notify the DataGridView that the contents of the cell
                // have changed.
                valueChanged = true;
                this.EditingControlDataGridView.NotifyCurrentCellDirty(true);
                base.OnValueChanged(eventargs);
            }
        }
    }

    // Time Format Class  //


    public partial class TimeFormat : DataGridViewColumn
    {
        public class TimeFormatColumn : DataGridViewColumn
        {
            public TimeFormatColumn()
                : base(new TimeFormatCell())
            {
            }

            public override DataGridViewCell CellTemplate
            {
                get
                {
                    return base.CellTemplate;
                }
                set
                {
                    // Ensure that the cell used for the template is a CalendarCell.
                    if (value != null &&
                        !value.GetType().IsAssignableFrom(typeof(TimeFormatCell)))
                    {
                        throw new InvalidCastException("Must be a TimeFormatCell");
                    }
                    base.CellTemplate = value;
                }
            }
        }

        public class TimeFormatCell : DataGridViewTextBoxCell
        {

            public TimeFormatCell()
                : base()
            {
                // Use the short date format.
                //Thread.CurrentThread.CurrentCulture = new CultureInfo("nb-NO");


                this.Style.Format = "HH:mm:ss";
                //this.Style.Format = "hh:mm tt";

            }

            public override void InitializeEditingControl(int rowIndex, object
                initialFormattedValue, DataGridViewCellStyle dataGridViewCellStyle)
            {
                // Set the value of the editing control to the current cell value.
                base.InitializeEditingControl(rowIndex, initialFormattedValue,
                    dataGridViewCellStyle);
                TimeFormatEditingControl ctl =
                    DataGridView.EditingControl as TimeFormatEditingControl;
                // Use the default row value when Value property is null.
                if (this.Value == null)
                {
                    ctl.Value = Convert.ToDateTime(Convert.ToDateTime(DateTime.Now).ToString("dd/MM/yyyy") + " 00:00:00");
                }
                else
                {
                    ctl.Value = Convert.ToDateTime(Convert.ToDateTime(DateTime.Now).ToString("dd/MM/yyyy") + " 00:00:00");
                }
            }

            public override Type EditType
            {
                get
                {
                    // Return the type of the editing control that CalendarCell uses.
                    return typeof(TimeFormatEditingControl);
                }
            }

            public override Type ValueType
            {
                get
                {
                    // Return the type of the value that CalendarCell contains.

                    return typeof(DateTime);

                }
            }

            //public override object DefaultNewRowValue
            //{
            //    //get
            //    //{
            //    //    // Use the current date and time as the default value.
            //    //    return DateTime.Now;
            //    //}
            //}
        }

        class TimeFormatEditingControl : DateTimePicker, IDataGridViewEditingControl
        {
            DataGridView dataGridView;
            private bool valueChanged = true;
            int rowIndex;

            public TimeFormatEditingControl()
            {
                //this.Format = DateTimePickerFormat.Time;
                //this.ShowUpDown = true;

                this.Format = DateTimePickerFormat.Custom;
                this.CustomFormat = "HH:mm:ss";
                this.ShowUpDown = true;
            }

            // Implements the IDataGridViewEditingControl.EditingControlFormattedValue 
            // property.
            public object EditingControlFormattedValue
            {
                get
                {
                    //123
                    //return this.Value.ToShortTimeString();
                    return this.Value.ToString("HH:mm:ss");

                }
                set
                {
                    if (value is String)
                    {
                        try
                        {
                            // This will throw an exception of the string is 
                            // null, empty, or not in the format of a date.
                            this.Value = Convert.ToDateTime(Convert.ToDateTime(DateTime.Now).ToString("dd/MM/yyyy") + " 00:00:00");
                        }
                        catch
                        {
                            // In the case of an exception, just use the 
                            // default value so we're not left with a null
                            // value.

                            this.Value = Convert.ToDateTime(Convert.ToDateTime(DateTime.Now).ToString("dd/MM/yyyy") + " 00:00:00");
                        }
                    }
                }
            }

            // Implements the 
            // IDataGridViewEditingControl.GetEditingControlFormattedValue method.
            public object GetEditingControlFormattedValue(
                DataGridViewDataErrorContexts context)
            {
                return EditingControlFormattedValue;
            }

            // Implements the 
            // IDataGridViewEditingControl.ApplyCellStyleToEditingControl method.
            public void ApplyCellStyleToEditingControl(
                DataGridViewCellStyle dataGridViewCellStyle)
            {
                this.Font = dataGridViewCellStyle.Font;
                this.CalendarForeColor = dataGridViewCellStyle.ForeColor;
                this.CalendarMonthBackground = dataGridViewCellStyle.BackColor;
            }

            // Implements the IDataGridViewEditingControl.EditingControlRowIndex 
            // property.
            public int EditingControlRowIndex
            {
                get
                {
                    return rowIndex;
                }
                set
                {
                    rowIndex = value;
                }
            }

            // Implements the IDataGridViewEditingControl.EditingControlWantsInputKey 
            // method.
            public bool EditingControlWantsInputKey(
                Keys key, bool dataGridViewWantsInputKey)
            {
                // Let the DateTimePicker handle the keys listed.
                switch (key & Keys.KeyCode)
                {
                    case Keys.Left:
                    case Keys.Up:
                    case Keys.Down:
                    case Keys.Right:
                    case Keys.Home:
                    case Keys.End:
                    case Keys.PageDown:
                    case Keys.PageUp:
                        return true;
                    default:
                        return !dataGridViewWantsInputKey;
                }
            }

            // Implements the IDataGridViewEditingControl.PrepareEditingControlForEdit 
            // method.
            public void PrepareEditingControlForEdit(bool selectAll)
            {
                // No preparation needs to be done.

            }

            // Implements the IDataGridViewEditingControl
            // .RepositionEditingControlOnValueChange property.
            public bool RepositionEditingControlOnValueChange
            {
                get
                {
                    return true;
                }
            }

            // Implements the IDataGridViewEditingControl
            // .EditingControlDataGridView property.
            public DataGridView EditingControlDataGridView
            {
                get
                {
                    return dataGridView;
                }
                set
                {
                    dataGridView = value;
                }
            }

            // Implements the IDataGridViewEditingControl
            // .EditingControlValueChanged property.
            public bool EditingControlValueChanged
            {
                get
                {
                    return valueChanged;
                }
                set
                {
                    valueChanged = value;
                }
            }

            // Implements the IDataGridViewEditingControl
            // .EditingPanelCursor property.
            public Cursor EditingPanelCursor
            {
                get
                {
                    return base.Cursor;
                }
            }

            protected override void OnValueChanged(EventArgs eventargs)
            {
                // Notify the DataGridView that the contents of the cell
                // have changed.
                valueChanged = true;
                this.EditingControlDataGridView.NotifyCurrentCellDirty(true);
                base.OnValueChanged(eventargs);

            }
        }
    }
}