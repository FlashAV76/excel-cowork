using System.Windows;
using System.Windows.Controls;

namespace ExcelAiAddin.TaskPane
{
    public class ChatMessageTemplateSelector : DataTemplateSelector
    {
        public DataTemplate UserTemplate { get; set; }
        public DataTemplate SystemTemplate { get; set; }
        public DataTemplate ThinkingTemplate { get; set; }
        public DataTemplate ResponseTemplate { get; set; }

        public override DataTemplate SelectTemplate(object item, DependencyObject container)
        {
            if (item is ChatMessage msg)
            {
                switch (msg.Type)
                {
                    case MessageType.User: return UserTemplate;
                    case MessageType.System: return SystemTemplate;
                    case MessageType.Thinking: return ThinkingTemplate;
                    case MessageType.Response: return ResponseTemplate;
                }
            }
            return null;
        }
    }
}
