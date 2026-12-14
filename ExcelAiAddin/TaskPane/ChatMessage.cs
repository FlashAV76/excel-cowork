namespace ExcelAiAddin.TaskPane
{
    public enum MessageType
    {
        User,
        System,
        Thinking,
        Response
    }

    public class ChatMessage
    {
        public string Text { get; set; }
        public MessageType Type { get; set; }
    }
}
