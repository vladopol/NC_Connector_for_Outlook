// Copyright (c) 2025 Bastian Kleinschmidt
// Licensed under the GNU Affero General Public License v3.0.
// See LICENSE.txt for details.

using System;
using System.Collections.Generic;
using NcTalkOutlookAddIn.Models;
using NcTalkOutlookAddIn.Utilities;

namespace NcTalkOutlookAddIn.Settings
{
        // Persistent add-in settings (credentials, sharing/IFB options, etc.).
    internal class AddinSettings
    {
        internal const string DefaultFileLinkBasePath = "Outlook";

        internal const string DefaultCalDavCalendarName = "personal";

        public AddinSettings()
        {
            ServerUrl = string.Empty;
            Username = string.Empty;
            AppPassword = string.Empty;
            AuthMode = AuthenticationMode.LoginFlow;
            IfbCacheHours = 24;
            IfbPreviousFreeBusyPath = string.Empty;
            DebugLoggingEnabled = false;
            LogAnonymizationEnabled = true;
            TransportTlsUseSystemDefault = false;
            TransportTlsEnable12 = true;
            TransportTlsEnable13 = false;
            LastKnownServerVersion = string.Empty;
            FileLinkBasePath = DefaultFileLinkBasePath;
            // Empty on purpose. Seeding this with Strings.SharingDefaultShareNameLabel put the
            // field's own caption into the value, which then became the real folder name on
            // Nextcloud. Left empty, FileLinkWizardForm applies its localized fallback instead.
            SharingDefaultShareName = string.Empty;
            SharingDefaultPermCreate = false;
            SharingDefaultPermWrite = false;
            SharingDefaultPermDelete = false;
            SharingDefaultPasswordEnabled = true;
            SharingDefaultPasswordSeparateEnabled = false;
            SharingDefaultExpireDays = 30;
            SharingAttachmentsAlwaysConnector = false;
            SharingAttachmentsOfferAboveEnabled = true;
            SharingAttachmentsOfferAboveMb = 25;
            ShareBlockLang = "default";
            EventDescriptionLang = "default";
            TalkDefaultLobbyEnabled = true;
            TalkDefaultSearchVisible = false;
            TalkDefaultRoomType = TalkRoomType.EventConversation;
            // A room password is the exception, not the rule: the meeting link plus the lobby
            // already gate entry, and the dialog now offers the password as an explicit action.
            TalkDefaultPasswordEnabled = false;
            TalkDefaultAddUsers = true;
            TalkDefaultAddGuests = false;
            // On by default: an event conversation takes its name, description and time from the
            // meeting in the Nextcloud calendar, so without this sync later edits to the meeting never
            // reach the Talk room (Talk rejects direct updates of event conversations).
            CalDavSyncEnabled = true;
            CalDavSyncDefaultApplied = false;
            CalDavCalendarName = DefaultCalDavCalendarName;
            TalkDeleteRoomOnEventDelete = false;
        }

        public string ServerUrl { get; set; }

        public string Username { get; set; }

        public string AppPassword { get; set; }

        public AuthenticationMode AuthMode { get; set; }

        public int IfbCacheHours { get; set; }

        public string IfbPreviousFreeBusyPath { get; set; }

        public bool DebugLoggingEnabled { get; set; }

        public bool LogAnonymizationEnabled { get; set; }

        public bool TransportTlsUseSystemDefault { get; set; }

        public bool TransportTlsEnable12 { get; set; }

        public bool TransportTlsEnable13 { get; set; }

        public string LastKnownServerVersion { get; set; }

        public string FileLinkBasePath { get; set; }

        public string SharingDefaultShareName { get; set; }

        public bool SharingDefaultPermCreate { get; set; }

        public bool SharingDefaultPermWrite { get; set; }

        public bool SharingDefaultPermDelete { get; set; }

        public bool SharingDefaultPasswordEnabled { get; set; }

        public bool SharingDefaultPasswordSeparateEnabled { get; set; }

        public int SharingDefaultExpireDays { get; set; }

        public bool SharingAttachmentsAlwaysConnector { get; set; }

        public bool SharingAttachmentsOfferAboveEnabled { get; set; }

        public int SharingAttachmentsOfferAboveMb { get; set; }

        public string ShareBlockLang { get; set; }

        public string EventDescriptionLang { get; set; }

        public bool TalkDefaultLobbyEnabled { get; set; }

        public bool TalkDefaultSearchVisible { get; set; }

        public TalkRoomType TalkDefaultRoomType { get; set; }

        public bool TalkDefaultPasswordEnabled { get; set; }

        public bool TalkDefaultAddUsers { get; set; }

        public bool TalkDefaultAddGuests { get; set; }

        public bool CalDavSyncEnabled { get; set; }

        // One-time marker: set once the "CalDAV sync on by default" change of 3.1.0.26 has been
        // applied to this profile, so a user who turns the sync off afterwards keeps it off.
        public bool CalDavSyncDefaultApplied { get; set; }

        public string CalDavCalendarName { get; set; }

        public bool TalkDeleteRoomOnEventDelete { get; set; }

        public AddinSettings Clone()
        {
            var copy = (AddinSettings)MemberwiseClone();
            return copy;
        }
    }
}
