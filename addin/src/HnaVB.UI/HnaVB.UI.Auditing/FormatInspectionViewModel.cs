using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Linq;
using System.Windows.Input;
using HnaVB.Core.Auditing;
using HnaVB.UI.Common;

namespace HnaVB.UI.Auditing;

public class FormatInspectionViewModel : ViewModelBase
{
	private FormatInspectionReport _report;

	private int _filterMode = 1;

	private bool _isApplying;

	private string _progressText = "";

	private int _progressPercent;

	public FormatInspectionReport Report
	{
		get
		{
			return _report;
		}
		set
		{
			if (SetProperty(ref _report, value, "Report"))
			{
				RefreshGroups();
			}
		}
	}

	public ObservableCollection<FormatInspectionGroup> DisplayGroups { get; } = new ObservableCollection<FormatInspectionGroup>();

	public int FilterMode
	{
		get
		{
			return _filterMode;
		}
		set
		{
			if (SetProperty(ref _filterMode, value, "FilterMode"))
			{
				OnPropertyChanged("IsFilterAll");
				OnPropertyChanged("IsFilterIssues");
				OnPropertyChanged("IsFilterPassed");
				OnPropertyChanged("ShowOnlyIssues");
				RefreshGroups();
			}
		}
	}

	public bool IsFilterAll => _filterMode == 0;

	public bool IsFilterIssues => _filterMode == 1;

	public bool IsFilterPassed => _filterMode == 2;

	public bool ShowOnlyIssues
	{
		get
		{
			return _filterMode == 1;
		}
		set
		{
			FilterMode = (value ? 1 : 0);
		}
	}

	public bool IsApplying
	{
		get
		{
			return _isApplying;
		}
		set
		{
			SetProperty(ref _isApplying, value, "IsApplying");
		}
	}

	public string ProgressText
	{
		get
		{
			return _progressText;
		}
		set
		{
			SetProperty(ref _progressText, value, "ProgressText");
		}
	}

	public int ProgressPercent
	{
		get
		{
			return _progressPercent;
		}
		set
		{
			SetProperty(ref _progressPercent, value, "ProgressPercent");
		}
	}

	public int SelectedCount => _report?.AllItems.Count((FormatInspectionItem i) => i.IsSelected) ?? 0;

	public int TotalChecks => _report?.TotalChecks ?? 0;

	public int IssuesCount => _report?.IssuesCount ?? 0;

	public int PassedCount => _report?.PassedCount ?? 0;

	public bool HasAnyIssues => IssuesCount > 0;

	public bool HasNoItemsToShow => DisplayGroups.Count == 0;

	public string ApplyButtonText
	{
		get
		{
			if (SelectedCount <= 0)
			{
				return "Khắc phục thể thức";
			}
			return $"Khắc phục ({SelectedCount} mục)";
		}
	}

	public bool CanApply
	{
		get
		{
			if (SelectedCount > 0)
			{
				return !IsApplying;
			}
			return false;
		}
	}

	public ICommand SelectAllCommand { get; }

	public ICommand DeselectAllCommand { get; }

	public ICommand ToggleOnlyIssuesCommand { get; }

	public ICommand SetFilterAllCommand { get; }

	public ICommand SetFilterIssuesCommand { get; }

	public ICommand SetFilterPassedCommand { get; }

	public event Action RequestClose;

	public event Action<HashSet<string>> RequestApply;

	public FormatInspectionViewModel(FormatInspectionReport report)
	{
		_report = report;
		SelectAllCommand = new RelayCommand(SelectAll);
		DeselectAllCommand = new RelayCommand(DeselectAll);
		ToggleOnlyIssuesCommand = new RelayCommand((Action)delegate
		{
			ShowOnlyIssues = !ShowOnlyIssues;
		}, (Func<bool>)null);
		SetFilterAllCommand = new RelayCommand((Action)delegate
		{
			FilterMode = 0;
		}, (Func<bool>)null);
		SetFilterIssuesCommand = new RelayCommand((Action)delegate
		{
			FilterMode = 1;
		}, (Func<bool>)null);
		SetFilterPassedCommand = new RelayCommand((Action)delegate
		{
			FilterMode = 2;
		}, (Func<bool>)null);
		HookItemEvents();
		RefreshGroups();
	}

	private void HookItemEvents()
	{
		if (_report?.AllItems == null)
		{
			return;
		}
		foreach (FormatInspectionItem allItem in _report.AllItems)
		{
			allItem.PropertyChanged += delegate(object s, PropertyChangedEventArgs e)
			{
				if (e.PropertyName == "IsSelected")
				{
					OnPropertyChanged("SelectedCount");
					OnPropertyChanged("ApplyButtonText");
					OnPropertyChanged("CanApply");
				}
			};
		}
	}

	public void RefreshGroups()
	{
		DisplayGroups.Clear();
		if (_report?.Groups == null)
		{
			return;
		}
		foreach (FormatInspectionGroup group in _report.Groups)
		{
			List<FormatInspectionItem> list = ((_filterMode == 1) ? group.Items.Where((FormatInspectionItem i) => i.HasIssue).ToList() : ((_filterMode != 2) ? group.Items.ToList() : group.Items.Where((FormatInspectionItem i) => !i.HasIssue).ToList()));
			if (list.Count != 0)
			{
				FormatInspectionGroup item = new FormatInspectionGroup
				{
					GroupType = group.GroupType,
					GroupName = group.GroupName,
					IconGlyph = group.IconGlyph,
					Items = list
				};
				DisplayGroups.Add(item);
			}
		}
		OnPropertyChanged("SelectedCount");
		OnPropertyChanged("ApplyButtonText");
		OnPropertyChanged("CanApply");
		OnPropertyChanged("HasAnyIssues");
		OnPropertyChanged("HasNoItemsToShow");
	}

	public void SelectAll()
	{
		if (_report?.AllItems == null)
		{
			return;
		}
		IEnumerable<FormatInspectionItem> enumerable;
		if (_filterMode != 1)
		{
			IEnumerable<FormatInspectionItem> allItems = _report.AllItems;
			enumerable = allItems;
		}
		else
		{
			enumerable = _report.AllItems.Where((FormatInspectionItem i) => i.HasIssue);
		}
		foreach (FormatInspectionItem item in enumerable)
		{
			item.IsSelected = true;
		}
	}

	public void DeselectAll()
	{
		if (_report?.AllItems == null)
		{
			return;
		}
		foreach (FormatInspectionItem allItem in _report.AllItems)
		{
			allItem.IsSelected = false;
		}
	}

	public void SelectOnlyIssues()
	{
		if (_report?.AllItems == null)
		{
			return;
		}
		foreach (FormatInspectionItem allItem in _report.AllItems)
		{
			allItem.IsSelected = allItem.HasIssue;
		}
	}

	public void ExecuteApply()
	{
		HashSet<string> obj = new HashSet<string>(from i in _report.AllItems
			where i.IsSelected
			select i.Id, StringComparer.OrdinalIgnoreCase);
		this.RequestApply?.Invoke(obj);
	}

	public void Close()
	{
		this.RequestClose?.Invoke();
	}
}
