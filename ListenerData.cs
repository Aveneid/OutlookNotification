using System;
using System.Collections.Generic;

namespace OutlookNotificationAddIn
{
	[Serializable]
	public class ListenerData
	{
		public string Sender { get; set; }
		public string Receiver { get; set; }
		public string Topic { get; set; }
		public List<string> MonitoredFolders { get; set; }

		public ListenerData()
		{
			Sender = string.Empty;
			Receiver = string.Empty;
			Topic = string.Empty;
			MonitoredFolders = new List<string>();
		}
	}
}
