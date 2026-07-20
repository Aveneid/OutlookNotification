using System;
using System.IO;
using System.Xml.Serialization;

namespace OutlookNotificationAddIn
{
	public static class SettingsService
	{
		private static string GetPath()
		{
			string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "OutlookNotificationAddIn");
			if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
			return Path.Combine(dir, "settings.xml");
		}

		public static SettingsData Load()
		{
			try
			{
				string path = GetPath();
				if (!File.Exists(path)) return new SettingsData();
				using (var fs = File.OpenRead(path))
				{
					var ser = new XmlSerializer(typeof(SettingsData));
					return (SettingsData)ser.Deserialize(fs);
				}
			}
			catch
			{
				return new SettingsData();
			}
		}

		public static void Save(SettingsData data)
		{
			try
			{
				string path = GetPath();
				using (var fs = File.Create(path))
				{
					var ser = new XmlSerializer(typeof(SettingsData));
					ser.Serialize(fs, data);
				}
			}
			catch
			{
				// ignore write errors
			}
		}
	}
}
