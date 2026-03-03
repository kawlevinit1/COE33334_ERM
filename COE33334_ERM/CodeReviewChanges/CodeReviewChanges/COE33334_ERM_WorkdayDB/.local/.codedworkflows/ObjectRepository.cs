using UiPath.CodedWorkflows.DescriptorIntegration;

namespace COE33334_ERM_WorkdayDB.ObjectRepository
{
    public static class Descriptors
    {
    }
}

namespace COE33334_ERM_WorkdayDB._Implementation
{
    internal class ScreenDescriptorDefinition : IScreenDescriptorDefinition
    {
        public IScreenDescriptor Screen { get; set; }
        public string Reference { get; set; }
        public string DisplayName { get; set; }
    }

    internal class ElementDescriptorDefinition : IElementDescriptorDefinition
    {
        public IScreenDescriptor Screen { get; set; }
        public string Reference { get; set; }
        public string DisplayName { get; set; }
        public IElementDescriptor ParentElement { get; set; }
        public IElementDescriptor Element { get; set; }
    }
}