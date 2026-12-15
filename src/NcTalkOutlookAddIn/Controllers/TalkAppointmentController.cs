// Copyright (c) 2025 Bastian Kleinschmidt
// Licensed under the GNU Affero General Public License v3.0.
// See LICENSE.txt for details.

using System;
using System.Collections.Generic;
using System.Globalization;
using System.Net;
using System.Text;
using NcTalkOutlookAddIn.Models;
using NcTalkOutlookAddIn.Services;
using NcTalkOutlookAddIn.Utilities;
using Outlook = Microsoft.Office.Interop.Outlook;

namespace NcTalkOutlookAddIn.Controllers
{
    internal sealed class TalkAppointmentController
    {
        private readonly NextcloudTalkAddIn _owner;

        internal TalkAppointmentController(NextcloudTalkAddIn owner)
        {
            _owner = owner;
        }

        internal void ApplyRoomToAppointment(Outlook.AppointmentItem appointment, TalkRoomRequest request, TalkRoomCreationResult result)
        {
            // COM lifecycle guard: appointment/result may be unavailable during event teardown.
            if (appointment == null || result == null)
            {
                return;
            }

            NextcloudTalkAddIn.LogTalkMessage(
                "Writing talk data to appointment (token="
                + result.RoomToken
                + ", type="
                + request.RoomType
                + ", lobby="
                + request.LobbyEnabled
                + ", search="
                + request.SearchVisible
                + ", passwordSet="
                + (!string.IsNullOrEmpty(request.Password))
                + ", addUsers="
                + request.AddUsers
                + ", addGuests="
                + request.AddGuests
                + ", moderators="
                + (request.ModeratorIds == null ? 0 : request.ModeratorIds.Count)
                + ").");

            // The appointment's subject is deliberately left alone. It is the source of the room
            // name, not a copy of it — writing back here used to silently rename the user's meeting
            // whenever Outlook had not yet committed a freshly typed subject to the COM object, and
            // the dialog fell back to its placeholder title.

            appointment.Location = result.RoomUrl;
            string normalizedDescriptionType = NextcloudTalkAddIn.NormalizeTalkEventDescriptionType(request.DescriptionType);
            if (string.Equals(normalizedDescriptionType, "html", StringComparison.OrdinalIgnoreCase))
            {
                // AppointmentItem HTML body read is intentionally disabled for compatibility.
                string updatedHtmlBody = TalkDescriptionTemplateController.UpdateHtmlBodyWithTalkBlock(
                    string.Empty,
                    appointment.Body,
                    result.RoomUrl,
                    request.Password,
                    request.DescriptionLanguage,
                    request.InvitationTemplate);
                if (!NextcloudTalkAddIn.TryWriteAppointmentHtmlBody(appointment, updatedHtmlBody))
                {
                    NextcloudTalkAddIn.LogTalkMessage("Appointment HTML editor unavailable, falling back to plain-text Talk block insertion.");
                    appointment.Body = TalkDescriptionTemplateController.UpdateBodyWithTalkBlock(
                        appointment.Body,
                        result.RoomUrl,
                        request.Password,
                        request.DescriptionLanguage,
                        request.InvitationTemplate);
                }
            }
            else
            {
                string block = TalkDescriptionTemplateController.BuildPlainTalkBlock(
                    result.RoomUrl,
                    request.Password,
                    request.DescriptionLanguage,
                    request.InvitationTemplate);
                if (!TryInsertTalkBlockAtCursor(appointment, block))
                {
                    appointment.Body = TalkDescriptionTemplateController.UpdateBodyWithTalkBlock(
                        appointment.Body,
                        result.RoomUrl,
                        request.Password,
                        request.DescriptionLanguage,
                        request.InvitationTemplate);
                }
            }

            // Additional moderators are promoted after creation; the organizer keeps ownership and
            // stays in the room. The X-NCTALK-DELEGATE* properties are deliberately not written any
            // more — see IsDelegatedToOtherUser for why the reader side is still kept.
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalDelegate);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalDelegateName);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalDelegated);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalDelegateReady);

            long ignoredStartEpoch;
            PersistCoreIcalProperties(
                appointment,
                result.RoomToken,
                result.RoomUrl,
                request.LobbyEnabled,
                result.CreatedAsEventConversation,
                out ignoredStartEpoch);
            SetUserProperty(appointment, NextcloudTalkAddIn.IcalAddUsers, Outlook.OlUserPropertyType.olText, request.AddUsers ? "TRUE" : "FALSE");
            SetUserProperty(appointment, NextcloudTalkAddIn.IcalAddGuests, Outlook.OlUserPropertyType.olText, request.AddGuests ? "TRUE" : "FALSE");
            NextcloudTalkAddIn.LogTalkMessage("X-NCTALK fields updated (token set, lobby=" + request.LobbyEnabled + ", search=" + request.SearchVisible + ").");

            _owner.RegisterSubscription(appointment, result);

            // The description push is a network call and must not run on the UI thread. Read the
            // body here (COM), then hand the plain string to a background task.
            if (!result.CreatedAsEventConversation)
            {
                string description = BuildDescriptionPayload(appointment) ?? string.Empty;
                _owner.QueueRoomDescriptionUpdate(result.RoomToken, description, result.CreatedAsEventConversation);
            }

            _owner.QueueModeratorPromotion(result.RoomToken, request.ModeratorIds);
        }

        // Read-only counterpart of the objectId that PersistCoreIcalProperties stores. Used by the
        // deferred post-write pass, which must not dirty an appointment that Outlook already saved.
        internal bool TryReadAppointmentObjectId(Outlook.AppointmentItem appointment, string roomToken, out string objectId)
        {
            objectId = null;
            if (appointment == null)
            {
                return false;
            }

            DateTime start;
            DateTime end;
            try
            {
                start = appointment.Start;
                end = appointment.End;
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Talk, "Failed to read appointment time (token=" + (roomToken ?? "n/a") + ").", ex);
                return false;
            }

            long? startEpoch = TimeUtilities.ToUnixTimeSeconds(start);
            long? endEpoch = TimeUtilities.ToUnixTimeSeconds(end);
            if (!startEpoch.HasValue || startEpoch.Value <= 0 || !endEpoch.HasValue || endEpoch.Value <= 0)
            {
                return false;
            }

            objectId = startEpoch.Value.ToString(CultureInfo.InvariantCulture)
                       + "#"
                       + endEpoch.Value.ToString(CultureInfo.InvariantCulture);
            return true;
        }

        internal bool PersistCoreIcalProperties(
            Outlook.AppointmentItem appointment,
            string roomToken,
            string roomUrl,
            bool lobbyEnabled,
            bool isEventConversation,
            out long startEpoch)
        {
            startEpoch = 0;
            if (appointment == null || string.IsNullOrWhiteSpace(roomToken))
            {
                return false;
            }

            string normalizedRoomToken = roomToken.Trim();
            SetUserProperty(appointment, NextcloudTalkAddIn.IcalToken, Outlook.OlUserPropertyType.olText, normalizedRoomToken);
            if (!string.IsNullOrWhiteSpace(roomUrl))
            {
                SetUserProperty(appointment, NextcloudTalkAddIn.IcalUrl, Outlook.OlUserPropertyType.olText, roomUrl.Trim());
            }
            SetUserProperty(appointment, NextcloudTalkAddIn.IcalLobby, Outlook.OlUserPropertyType.olText, lobbyEnabled ? "TRUE" : "FALSE");
            SetUserProperty(appointment, NextcloudTalkAddIn.IcalEvent, Outlook.OlUserPropertyType.olText, isEventConversation ? "event" : "standard");

            DateTime start;
            DateTime end;
            try
            {
                start = appointment.Start;
                end = appointment.End;
            }
            catch (Exception ex)
            {
                RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalStart);
                RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalObjectId);
                DiagnosticsLogger.LogException(LogCategories.Talk, "Failed to read appointment time while persisting X-NCTALK core fields (token=" + normalizedRoomToken + ").", ex);
                return false;
            }

            long? startValue = TimeUtilities.ToUnixTimeSeconds(start);
            long? endValue = TimeUtilities.ToUnixTimeSeconds(end);
            if (!startValue.HasValue || startValue.Value <= 0)
            {
                RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalStart);
                RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalObjectId);
                NextcloudTalkAddIn.LogTalkMessage("X-NCTALK core fields persisted without valid start (token=" + normalizedRoomToken + ", lobby=" + lobbyEnabled + ", event=" + isEventConversation + ").");
                return false;
            }

            startEpoch = startValue.Value;
            SetUserProperty(appointment, NextcloudTalkAddIn.IcalStart, Outlook.OlUserPropertyType.olText, startEpoch.ToString(CultureInfo.InvariantCulture));
            if (endValue.HasValue && endValue.Value > 0)
            {
                string objectId = startEpoch.ToString(CultureInfo.InvariantCulture) + "#" + endValue.Value.ToString(CultureInfo.InvariantCulture);
                SetUserProperty(appointment, NextcloudTalkAddIn.IcalObjectId, Outlook.OlUserPropertyType.olText, objectId);
            }
            else
            {
                RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalObjectId);
            }

            NextcloudTalkAddIn.LogTalkMessage("X-NCTALK core fields persisted (token=" + normalizedRoomToken + ", lobby=" + lobbyEnabled + ", event=" + isEventConversation + ", startEpoch=" + startEpoch.ToString(CultureInfo.InvariantCulture) + ").");
            return true;
        }

        internal void ResolveRuntimeRoomTraits(
            Outlook.AppointmentItem appointment,
            string roomToken,
            bool fallbackLobbyEnabled,
            bool fallbackIsEventConversation,
            out bool lobbyKnown,
            out bool lobbyEnabled,
            out bool isEventConversation)
        {
            bool? resolvedLobby = null;
            bool? resolvedEventConversation = null;

            try
            {
                bool hasLobbyFlag = HasUserProperty(appointment, NextcloudTalkAddIn.IcalLobby);
                if (hasLobbyFlag)
                {
                    resolvedLobby = GetUserPropertyBool(appointment, NextcloudTalkAddIn.IcalLobby);
                }

                TalkRoomType? roomType = GetRoomType(appointment);
                if (roomType.HasValue)
                {
                    resolvedEventConversation = roomType.Value == TalkRoomType.EventConversation;
                }
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Talk, "Failed to resolve runtime room traits (token=" + (roomToken ?? "n/a") + ").", ex);
            }

            lobbyKnown = resolvedLobby.HasValue;
            lobbyEnabled = resolvedLobby.HasValue ? resolvedLobby.Value : fallbackLobbyEnabled;
            isEventConversation = resolvedEventConversation.HasValue ? resolvedEventConversation.Value : fallbackIsEventConversation;
        }

        // Retained for appointments delegated by builds up to 3.1.0.15, which transferred moderation
        // and left the room. Nothing writes X-NCTALK-DELEGATED any more, so this returns false for
        // anything created since — but dropping the check would make the add-in start managing rooms
        // the organizer deliberately handed over and left.
        internal bool IsDelegatedToOtherUser(Outlook.AppointmentItem appointment, out string delegateId)
        {
            delegateId = GetUserPropertyText(appointment, NextcloudTalkAddIn.IcalDelegate) ?? string.Empty;
            bool delegated = GetUserPropertyBool(appointment, NextcloudTalkAddIn.IcalDelegated);

            if (!delegated || string.IsNullOrWhiteSpace(delegateId))
            {
                delegateId = string.Empty;
                return false;
            }
            string currentUser = _owner.CurrentSettings != null ? (_owner.CurrentSettings.Username ?? string.Empty) : string.Empty;
            if (string.IsNullOrWhiteSpace(currentUser))
            {
                return true;
            }
            return !string.Equals(delegateId.Trim(), currentUser.Trim(), StringComparison.OrdinalIgnoreCase);
        }

        internal bool IsDelegationPending(Outlook.AppointmentItem appointment, out string delegateId)
        {
            delegateId = GetUserPropertyText(appointment, NextcloudTalkAddIn.IcalDelegate) ?? string.Empty;
            bool delegated = GetUserPropertyBool(appointment, NextcloudTalkAddIn.IcalDelegated);

            if (delegated)
            {
                delegateId = string.Empty;
                return false;
            }
            return !string.IsNullOrWhiteSpace(delegateId);
        }

        // Outlook user properties are text fields with a practical size limit. Beyond this cap the
        // baseline is truncated, which can only cause a removal to be missed — never an unintended
        // removal — and a redundant add on the next sync (the API treats those as conflicts/no-ops).
        private const int AttendeeBaselineMaxLength = 4000;
        private const char AttendeeBaselineSeparator = ';';

        // Captures everything the Talk reconciliation needs, reading COM properties on the calling
        // (UI) thread so the sync itself can run in the background.
        internal TalkRoomSyncSnapshot BuildSyncSnapshot(
            Outlook.AppointmentItem appointment,
            string roomToken,
            bool lobbyKnown,
            bool lobbyEnabled,
            bool isEventConversation,
            bool timingChanged,
            string reason)
        {
            if (appointment == null || string.IsNullOrWhiteSpace(roomToken))
            {
                return null;
            }

            var snapshot = new TalkRoomSyncSnapshot();
            snapshot.RoomToken = roomToken.Trim();
            snapshot.Reason = reason;
            snapshot.IsEventConversation = isEventConversation;
            snapshot.LobbyEnabled = lobbyEnabled;
            snapshot.LobbyKnown = lobbyKnown;
            snapshot.TimingChanged = timingChanged;

            snapshot.Subject = GetNormalizedRoomName(appointment);
            snapshot.Description = BuildDescriptionPayload(appointment) ?? string.Empty;

            try
            {
                snapshot.Start = appointment.Start;
                snapshot.End = appointment.End;
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Talk, "Failed to read appointment time for the room sync snapshot (token=" + snapshot.RoomToken + ").", ex);
            }
            try
            {
                snapshot.EntryId = appointment.EntryID;
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Talk, "Failed to read EntryID for the room sync snapshot (token=" + snapshot.RoomToken + ").", ex);
            }

            snapshot.AddUsers = HasUserProperty(appointment, NextcloudTalkAddIn.IcalAddUsers)
                                && GetUserPropertyBool(appointment, NextcloudTalkAddIn.IcalAddUsers);
            snapshot.AddGuests = HasUserProperty(appointment, NextcloudTalkAddIn.IcalAddGuests)
                                 && GetUserPropertyBool(appointment, NextcloudTalkAddIn.IcalAddGuests);

            snapshot.CurrentAttendeeEmails = NormalizeEmails(NextcloudTalkAddIn.GetAppointmentAttendeeEmails(appointment));
            snapshot.PreviousAttendeeEmails = ReadAttendeeBaseline(appointment);
            return snapshot;
        }

        // Records the current attendee list as the new baseline. Called while the Write event is
        // still in flight so the value is persisted by the save that triggered the sync.
        internal void PersistAttendeeBaseline(Outlook.AppointmentItem appointment, List<string> emails)
        {
            if (appointment == null)
            {
                return;
            }

            string value = JoinAttendeeBaseline(emails);
            if (string.IsNullOrEmpty(value))
            {
                RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalAttendees);
                return;
            }

            SetUserProperty(appointment, NextcloudTalkAddIn.IcalAttendees, Outlook.OlUserPropertyType.olText, value);
        }

        internal static List<string> ReadAttendeeBaseline(Outlook.AppointmentItem appointment)
        {
            string raw = GetUserPropertyText(appointment, NextcloudTalkAddIn.IcalAttendees);
            var result = new List<string>();
            if (string.IsNullOrWhiteSpace(raw))
            {
                return result;
            }

            string[] parts = raw.Split(AttendeeBaselineSeparator);
            for (int i = 0; i < parts.Length; i++)
            {
                string value = parts[i] != null ? parts[i].Trim().ToLowerInvariant() : string.Empty;
                if (value.Length == 0 || result.Contains(value))
                {
                    continue;
                }
                result.Add(value);
            }
            return result;
        }

        private static string JoinAttendeeBaseline(List<string> emails)
        {
            if (emails == null || emails.Count == 0)
            {
                return string.Empty;
            }

            var builder = new StringBuilder();
            int truncated = 0;
            for (int i = 0; i < emails.Count; i++)
            {
                string email = emails[i];
                if (string.IsNullOrWhiteSpace(email))
                {
                    continue;
                }
                int additional = email.Length + (builder.Length > 0 ? 1 : 0);
                if (builder.Length + additional > AttendeeBaselineMaxLength)
                {
                    truncated = emails.Count - i;
                    break;
                }
                if (builder.Length > 0)
                {
                    builder.Append(AttendeeBaselineSeparator);
                }
                builder.Append(email);
            }
            if (truncated > 0)
            {
                NextcloudTalkAddIn.LogTalkMessage(
                    "Attendee baseline truncated (" + truncated.ToString(CultureInfo.InvariantCulture)
                    + " address(es) omitted); participant removal may be incomplete for this appointment.");
            }
            return builder.ToString();
        }

        private static List<string> NormalizeEmails(List<string> emails)
        {
            var result = new List<string>();
            if (emails == null)
            {
                return result;
            }
            for (int i = 0; i < emails.Count; i++)
            {
                string email = emails[i];
                if (string.IsNullOrWhiteSpace(email))
                {
                    continue;
                }
                email = email.Trim().ToLowerInvariant();
                if (!result.Contains(email))
                {
                    result.Add(email);
                }
            }
            return result;
        }

        internal void TryApplyDelegation(Outlook.AppointmentItem appointment, string roomToken)
        {
            if (appointment == null || string.IsNullOrWhiteSpace(roomToken) || _owner.CurrentSettings == null)
            {
                return;
            }
            string delegateId;
            if (!IsDelegationPending(appointment, out delegateId))
            {
                return;
            }
            string currentUser = _owner.CurrentSettings.Username ?? string.Empty;
            if (!string.IsNullOrEmpty(currentUser)
                && string.Equals(delegateId, currentUser, StringComparison.OrdinalIgnoreCase))
            {
                NextcloudTalkAddIn.LogTalkMessage("Delegation ignored (delegate == current user).");
                RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalDelegate);
                RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalDelegateName);
                RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalDelegated);
                RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalDelegateReady);
                return;
            }
            try
            {
                var service = _owner.CreateTalkService();
                NextcloudTalkAddIn.LogTalkMessage("Starting delegation (token=" + roomToken + ", delegate=" + delegateId + ").");

                service.AddUserParticipant(roomToken, delegateId);

                List<TalkParticipant> participants = service.GetParticipants(roomToken);
                int attendeeId = 0;
                for (int i = 0; i < participants.Count; i++)
                {
                    TalkParticipant participant = participants[i];
                    if (participant == null)
                    {
                        continue;
                    }
                    if (string.Equals(participant.ActorType, "users", StringComparison.OrdinalIgnoreCase)
                        && string.Equals(participant.ActorId, delegateId, StringComparison.OrdinalIgnoreCase))
                    {
                        attendeeId = participant.AttendeeId;
                        break;
                    }
                }
                if (attendeeId <= 0)
                {
                    NextcloudTalkAddIn.LogTalkMessage("Delegation failed: attendeeId not found (delegate=" + delegateId + ").");
                    return;
                }
                string promoteError;
                if (!service.PromoteModerator(roomToken, attendeeId, out promoteError))
                {
                    NextcloudTalkAddIn.LogTalkMessage("Delegation failed: moderator could not be assigned (" + promoteError + ").");
                    string warning = string.IsNullOrWhiteSpace(promoteError)
                        ? Strings.WarningModeratorTransferFailed
                        : string.Format(Strings.WarningModeratorTransferFailedWithReasonFormat, promoteError);
                    NextcloudTalkAddIn.ShowWarningDialog(warning);
                    return;
                }
                bool left = service.LeaveRoom(roomToken);
                NextcloudTalkAddIn.LogTalkMessage("Delegation completed (token=" + roomToken + ", delegate=" + delegateId + ", leftSelf=" + left + ").");

                SetUserProperty(appointment, NextcloudTalkAddIn.IcalDelegated, Outlook.OlUserPropertyType.olText, "TRUE");
                RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalDelegateReady);
            }
            catch (TalkServiceException ex)
            {
                NextcloudTalkAddIn.LogTalkMessage("Delegation failed: " + ex.Message);
                string message = ex.Message;
                NextcloudTalkAddIn.ShowWarningDialog(string.IsNullOrWhiteSpace(message)
                    ? Strings.WarningModeratorTransferFailed
                    : string.Format(Strings.WarningModeratorTransferFailedWithReasonFormat, message));
            }
            catch (Exception ex)
            {
                NextcloudTalkAddIn.LogTalkMessage("Unexpected error during delegation: " + ex.Message);
                string message = ex.Message;
                NextcloudTalkAddIn.ShowWarningDialog(string.IsNullOrWhiteSpace(message)
                    ? Strings.WarningModeratorTransferFailed
                    : string.Format(Strings.WarningModeratorTransferFailedWithReasonFormat, message));
            }
        }

        // Types the plain-text Talk block where the cursor stands in the open meeting window and
        // leaves the cursor one blank line below it, so the link lands where the organizer looks
        // (a meeting created from a long mail thread is otherwise read only at the top). Returns
        // false when the window or its editor is not available, or when the body already holds a
        // Talk block (room replacement): the caller then rewrites the whole body instead.
        private static bool TryInsertTalkBlockAtCursor(Outlook.AppointmentItem appointment, string block)
        {
            if (appointment == null || string.IsNullOrWhiteSpace(block))
            {
                return false;
            }

            Outlook.Inspector inspector = null;
            object document = null;
            object window = null;
            object selection = null;
            try
            {
                if (TalkDescriptionTemplateController.ContainsTalkBlock(appointment.Body ?? string.Empty))
                {
                    NextcloudTalkAddIn.LogTalkMessage("Appointment body already holds a Talk block; rewriting the body instead of inserting at the cursor.");
                    return false;
                }

                inspector = appointment.GetInspector;
                document = inspector != null ? inspector.WordEditor : null;
                // The document's own window, not Word's application-wide Selection: with several
                // items open, the latter may belong to another window.
                window = document != null ? OutlookWordEditorContext.GetProperty(document, "ActiveWindow") : null;
                selection = window != null ? OutlookWordEditorContext.GetProperty(window, "Selection") : null;
                if (selection == null)
                {
                    NextcloudTalkAddIn.LogTalkMessage("Appointment editor unavailable; Talk block goes to the top of the body.");
                    return false;
                }

                int start = OutlookWordEditorContext.GetIntProperty(selection, "Start");
                // Selected text is kept: the block goes in front of it.
                OutlookWordEditorContext.InvokeMethod(selection, "SetRange", new object[] { start, start });

                // Layout around the block, whatever the cursor position: the line the cursor is on
                // is never split; text before the block is followed by one blank line; the block;
                // one blank line; then the text that followed. The cursor ends up on the line after
                // that blank line.
                string before = start > 0 ? ReadDocumentText(document, start - 1, start) : string.Empty;
                bool atLineStart = before.Length == 0 || IsLineBreak(before);
                if (!atLineStart)
                {
                    // Mid-line: move to the nearest line break first, so the sentence stays whole.
                    // MoveUntil walks the document as Word sees it, hyperlink fields included.
                    OutlookWordEditorContext.InvokeMethod(selection, "MoveUntil", new object[] { "\r\v\f", WordForward });
                    start = OutlookWordEditorContext.GetIntProperty(selection, "Start");
                }
                bool textBefore;
                if (!atLineStart)
                {
                    textBefore = true;
                }
                else if (start < 2)
                {
                    // Top of the body, or the first line is empty.
                    textBefore = false;
                }
                else
                {
                    textBefore = !IsLineBreak(ReadDocumentText(document, start - 2, start - 1));
                }
                string at = ReadDocumentText(document, start, start + 1);
                bool textAfterOnLine = at.Length > 0 && !IsLineBreak(at);

                if (!atLineStart)
                {
                    // End the cursor's line before the blank line.
                    TypeParagraph(selection);
                }
                if (textBefore)
                {
                    TypeParagraph(selection);
                }

                string[] lines = block.Trim('\r', '\n').Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
                foreach (string line in lines)
                {
                    if (line.Length > 0)
                    {
                        OutlookWordEditorContext.InvokeMethod(selection, "TypeText", new object[] { line });
                    }
                    TypeParagraph(selection);
                }

                string placement;
                if (textAfterOnLine)
                {
                    // The rest of the line moves down under one blank line; the cursor is at its start.
                    TypeParagraph(selection);
                    placement = "text-after";
                }
                else
                {
                    // The cursor's line was empty from the cursor on: it becomes the blank line
                    // under the block, and the cursor moves to the line after it.
                    int position = OutlookWordEditorContext.GetIntProperty(selection, "Start");
                    int documentEnd = ReadDocumentEnd(document);
                    if (position + 1 < documentEnd)
                    {
                        OutlookWordEditorContext.InvokeMethod(selection, "SetRange", new object[] { position + 1, position + 1 });
                        placement = "empty-line";
                    }
                    else
                    {
                        // End of the body: add the blank line and a line for the cursor.
                        TypeParagraph(selection);
                        placement = "end";
                    }
                }

                NextcloudTalkAddIn.LogTalkMessage("Talk block inserted at the cursor (position=" + start + ", midLine=" + !atLineStart + ", textBefore=" + textBefore + ", placement=" + placement + ").");
                return true;
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Talk, "Failed to insert the Talk block at the cursor; falling back to a body rewrite.", ex);
                return false;
            }
            finally
            {
                ComInteropScope.TryRelease(selection, LogCategories.Talk, "Failed to release Word selection COM object.");
                ComInteropScope.TryRelease(window, LogCategories.Talk, "Failed to release Word window COM object.");
                ComInteropScope.TryRelease(document, LogCategories.Talk, "Failed to release Word editor COM object.");
                ComInteropScope.TryRelease(inspector, LogCategories.Talk, "Failed to release appointment inspector COM object.");
            }
        }

        // Word's wdForward: as far as the document goes.
        private const int WordForward = 1073741823;

        private static void TypeParagraph(object selection)
        {
            OutlookWordEditorContext.InvokeMethod(selection, "TypeParagraph", null);
        }

        // Paragraph mark, manual line break, end of table cell, page break.
        private static bool IsLineBreak(string character)
        {
            return character == "\r" || character == "\v" || character == "\a" || character == "\f";
        }

        private static int ReadDocumentEnd(object document)
        {
            object content = null;
            try
            {
                content = OutlookWordEditorContext.GetProperty(document, "Content");
                return content != null ? OutlookWordEditorContext.GetIntProperty(content, "End") : 0;
            }
            finally
            {
                ComInteropScope.TryRelease(content, LogCategories.Talk, "Failed to release Word content COM object.");
            }
        }

        private static string ReadDocumentText(object document, int start, int end)
        {
            object range = null;
            try
            {
                range = OutlookWordEditorContext.InvokeMethod(document, "Range", new object[] { start, end });
                object text = range != null ? OutlookWordEditorContext.GetProperty(range, "Text") : null;
                return text as string ?? string.Empty;
            }
            finally
            {
                ComInteropScope.TryRelease(range, LogCategories.Talk, "Failed to release Word range COM object.");
            }
        }

        private static string BuildDescriptionPayload(Outlook.AppointmentItem appointment)
        {
            // Defensive fallback: upstream callers are internal, but COM callbacks can still race.
            if (appointment == null)
            {
                return null;
            }
            string body = appointment.Body ?? string.Empty;
            return body.Trim();
        }

        internal static TalkRoomType? GetRoomType(Outlook.AppointmentItem appointment)
        {
            string eventRaw = GetUserPropertyText(appointment, NextcloudTalkAddIn.IcalEvent);
            if (!string.IsNullOrWhiteSpace(eventRaw))
            {
                string normalized = eventRaw.Trim();
                if (string.Equals(normalized, "event", StringComparison.OrdinalIgnoreCase))
                {
                    return TalkRoomType.EventConversation;
                }
                if (string.Equals(normalized, "standard", StringComparison.OrdinalIgnoreCase))
                {
                    return TalkRoomType.StandardRoom;
                }
            }
            return null;
        }

        internal void ClearTalkProperties(Outlook.AppointmentItem appointment)
        {
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalToken);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalUrl);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalLobby);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalStart);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalEvent);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalObjectId);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalAddUsers);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalAddGuests);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalDelegate);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalDelegateName);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalDelegated);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalDelegateReady);
            RemoveUserProperty(appointment, NextcloudTalkAddIn.IcalAttendees);
        }

        internal static void SetUserProperty(Outlook.AppointmentItem appointment, string name, Outlook.OlUserPropertyType type, object value)
        {
            if (appointment == null)
            {
                return;
            }
            try
            {
                Outlook.UserProperties properties = appointment.UserProperties;
                if (properties == null)
                {
                    return;
                }
                Outlook.UserProperty property = properties[name];
                if (property == null)
                {
                    property = properties.Add(name, type, true, Type.Missing);
                }
                if (property == null)
                {
                    return;
                }
                object currentValue = property.Value;
                if (UserPropertyValueEquals(currentValue, value))
                {
                    return;
                }

                property.Value = value;
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Core, "Failed to set user property '" + name + "'.", ex);
            }
        }

        private static bool UserPropertyValueEquals(object currentValue, object newValue)
        {
            if (currentValue == null && newValue == null)
            {
                return true;
            }
            if (currentValue == null || newValue == null)
            {
                return false;
            }

            string currentText = currentValue as string;
            string newText = newValue as string;
            if (currentText != null || newText != null)
            {
                return string.Equals(
                    Convert.ToString(currentValue, CultureInfo.InvariantCulture),
                    Convert.ToString(newValue, CultureInfo.InvariantCulture),
                    StringComparison.Ordinal);
            }

            return object.Equals(currentValue, newValue);
        }

        internal static string GetUserPropertyText(Outlook.AppointmentItem appointment, string name)
        {
            if (appointment == null)
            {
                return null;
            }
            try
            {
                var property = appointment.UserProperties[name];
                return property != null ? property.Value as string : null;
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Core, "Failed to read user property '" + name + "'.", ex);
                return null;
            }
        }

        internal static bool HasUserProperty(Outlook.AppointmentItem appointment, string name)
        {
            if (appointment == null)
            {
                return false;
            }
            try
            {
                return appointment.UserProperties[name] != null;
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Core, "Failed to check user property '" + name + "'.", ex);
                return false;
            }
        }

        internal static bool GetUserPropertyBool(Outlook.AppointmentItem appointment, string name)
        {
            if (appointment == null)
            {
                return false;
            }
            try
            {
                var property = appointment.UserProperties[name];
                if (property == null)
                {
                    return false;
                }

                object value = property.Value;
                if (value == null)
                {
                    return false;
                }
                if (value is bool)
                {
                    return (bool)value;
                }
                if (value is int)
                {
                    return (int)value != 0;
                }
                string text = value as string;
                if (!string.IsNullOrEmpty(text))
                {
                    bool boolParsed;
                    if (bool.TryParse(text, out boolParsed))
                    {
                        return boolParsed;
                    }
                    int numericParsed;
                    if (int.TryParse(text, out numericParsed))
                    {
                        return numericParsed != 0;
                    }
                }
                return false;
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Core, "Failed to read boolean user property '" + name + "'.", ex);
                return false;
            }
        }

        internal static void RemoveUserProperty(Outlook.AppointmentItem appointment, string name)
        {
            if (appointment == null)
            {
                return;
            }
            try
            {
                var property = appointment.UserProperties[name];
                if (property != null)
                {
                    property.Delete();
                }
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Core, "Failed to remove user property '" + name + "'.", ex);
            }
        }

        private static string GetNormalizedRoomName(Outlook.AppointmentItem appointment)
        {
            // Keep null-tolerant: caller paths run inside Outlook event handlers with COM races.
            if (appointment == null)
            {
                return string.Empty;
            }
            try
            {
                string subject = appointment.Subject;
                return string.IsNullOrWhiteSpace(subject) ? string.Empty : subject.Trim();
            }
            catch (Exception ex)
            {
                DiagnosticsLogger.LogException(LogCategories.Talk, "Failed to read appointment subject for room name sync.", ex);
                return string.Empty;
            }
        }
    }
}

