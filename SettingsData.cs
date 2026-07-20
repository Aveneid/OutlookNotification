using System;
using System.Collections.Generic;

namespace OutlookNotificationAddIn
{
	[Serializable]
	public class SettingsData
	{
		public List<ListenerData> Listeners { get; set; }

		public SettingsData()
		{

			Listeners = new List<ListenerData>();
		}
	}
}
