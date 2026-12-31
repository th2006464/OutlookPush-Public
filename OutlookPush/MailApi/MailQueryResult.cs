using System.Collections.Generic;
using System.Runtime.Serialization;

namespace OutlookPush.MailApi
{
    [DataContract]
    public sealed class MailQueryResult
    {
        [DataMember(Name="ok")] public bool Ok {get;set;}
        [DataMember(Name="error",EmitDefaultValue=false)] public string Error {get;set;}
        [DataMember(Name="folder",EmitDefaultValue=false)] public string Folder {get;set;}
        [DataMember(Name="connected")] public bool Connected {get;set;}
        [DataMember(Name="items",EmitDefaultValue=false)] public List<MailQueryItem> Items {get;set;}
        [DataMember(Name="nextOffset",EmitDefaultValue=false)] public int? NextOffset {get;set;}
        [DataMember(Name="scanned")] public int Scanned {get;set;}
        [DataMember(Name="skipped")] public int Skipped {get;set;}
        [DataMember(Name="draftId",EmitDefaultValue=false)] public string DraftId {get;set;}
        [DataMember(Name="to",EmitDefaultValue=false)] public string To {get;set;}
        [DataMember(Name="cc",EmitDefaultValue=false)] public string Cc {get;set;}
        [DataMember(Name="replyMode",EmitDefaultValue=false)] public string ReplyMode {get;set;}
        [DataMember(Name="quoteMode",EmitDefaultValue=false)] public string QuoteMode {get;set;}
        [DataMember(Name="signatureText",EmitDefaultValue=false)] public string SignatureText {get;set;}
        [DataMember(Name="replyQuoteModes",EmitDefaultValue=false)] public string[] ReplyQuoteModes {get;set;}
        [DataMember(Name="defaultQuoteMode",EmitDefaultValue=false)] public string DefaultQuoteMode {get;set;}
        [DataMember(Name="draftFormat",EmitDefaultValue=false)] public string DraftFormat {get;set;}
        [DataMember(Name="draftHtml",EmitDefaultValue=false)] public string DraftHtml {get;set;}
        [DataMember(Name="draftPlainText",EmitDefaultValue=false)] public string DraftPlainText {get;set;}
        [DataMember(Name="hasReplySignature",EmitDefaultValue=false)] public bool? HasReplySignature {get;set;}
        [DataMember(Name="omittedUnresolvedImageCount",EmitDefaultValue=false)] public int? OmittedUnresolvedImageCount {get;set;}
        [DataMember(Name="omittedAttachmentCount",EmitDefaultValue=false)] public int? OmittedAttachmentCount {get;set;}
        [DataMember(Name="diagnostic",EmitDefaultValue=false)] public string Diagnostic {get;set;}
        [DataMember(Name="subject",EmitDefaultValue=false)] public string Subject {get;set;}
        [DataMember(Name="from",EmitDefaultValue=false)] public string From {get;set;}
        [DataMember(Name="draftBody",EmitDefaultValue=false)] public string DraftBody {get;set;}
        [DataMember(Name="sendState",EmitDefaultValue=false)] public string SendState {get;set;}
        [DataMember(Name="composeAvailable",EmitDefaultValue=false)] public bool? ComposeAvailable {get;set;}
        [DataMember(Name="replyEnabled",EmitDefaultValue=false)] public bool? ReplyEnabled {get;set;}
        [DataMember(Name="replyModes",EmitDefaultValue=false)] public string[] ReplyModes {get;set;}
        [DataMember(Name="replyFormatting",EmitDefaultValue=false)] public string ReplyFormatting {get;set;}
        [DataMember(Name="replyAttachmentPolicy",EmitDefaultValue=false)] public string ReplyAttachmentPolicy {get;set;}
        [DataMember(Name="replyMissingImagePolicy",EmitDefaultValue=false)] public string ReplyMissingImagePolicy {get;set;}
        [DataMember(Name="pushEnabled",EmitDefaultValue=false)] public bool? PushEnabled {get;set;}
        [DataMember(Name="pushConfigured",EmitDefaultValue=false)] public bool? PushConfigured {get;set;}
        [DataMember(Name="pushManagementEnabled",EmitDefaultValue=false)] public bool? PushManagementEnabled {get;set;}
        [DataMember(Name="learningRead",EmitDefaultValue=false)] public string[] LearningRead {get;set;}
        [DataMember(Name="indexItems",EmitDefaultValue=false)] public List<MailIndexItem> IndexItems {get;set;}
        [DataMember(Name="snapshotId",EmitDefaultValue=false)] public string SnapshotId {get;set;}
        [DataMember(Name="scope",EmitDefaultValue=false)] public string Scope {get;set;}
        [DataMember(Name="total",EmitDefaultValue=false)] public int? Total {get;set;}
        [DataMember(Name="oldest",EmitDefaultValue=false)] public string Oldest {get;set;}
        [DataMember(Name="newest",EmitDefaultValue=false)] public string Newest {get;set;}
        [DataMember(Name="nonMail",EmitDefaultValue=false)] public int? NonMail {get;set;}
        [DataMember(Name="duplicates",EmitDefaultValue=false)] public int? Duplicates {get;set;}
        [DataMember(Name="bodyChunk",EmitDefaultValue=false)] public string BodyChunk {get;set;}
        [DataMember(Name="bodyLength",EmitDefaultValue=false)] public int? BodyLength {get;set;}
        [DataMember(Name="bodyOffset",EmitDefaultValue=false)] public int? BodyOffset {get;set;}
        [DataMember(Name="nextBodyOffset",EmitDefaultValue=false)] public int? NextBodyOffset {get;set;}
        [DataMember(Name="bodySha256",EmitDefaultValue=false)] public string BodyHash {get;set;}
        [DataMember(Name="quoteStart",EmitDefaultValue=false)] public int? QuoteStart {get;set;}
        public static MailQueryResult Fail(string error)
        { return new MailQueryResult { Ok=false,Error=error }; }
    }
    [DataContract]
    public sealed class MailIndexItem
    {
        [DataMember(Name="entryId")] public string EntryId {get;set;}
        [DataMember(Name="subject")] public string Subject {get;set;}
        [DataMember(Name="time")] public string Time {get;set;}
        [DataMember(Name="modifiedAt",EmitDefaultValue=false)] public string ModifiedAt {get;set;}
    }
    [DataContract]
    public sealed class MailQueryItem
    {
        [DataMember(Name="entryId")] public string EntryId {get;set;}
        [DataMember(Name="subject")] public string Subject {get;set;}
        [DataMember(Name="sender")] public string Sender {get;set;}
        [DataMember(Name="senderAddress")] public string SenderAddress {get;set;}
        [DataMember(Name="to")] public string To {get;set;}
        [DataMember(Name="cc")] public string Cc {get;set;}
        [DataMember(Name="time")] public string Time {get;set;}
        [DataMember(Name="unread")] public bool Unread {get;set;}
        [DataMember(Name="body",EmitDefaultValue=false)] public string Body {get;set;}
        [DataMember(Name="bodyTruncated")] public bool BodyTruncated {get;set;}
    }
}
