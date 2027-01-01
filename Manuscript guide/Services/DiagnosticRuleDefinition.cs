
namespace Manuscript_guide.Services
{
    public sealed class DiagnosticRuleDefinition
    {
        public DiagnosticRuleDefinition(
            string moduleType,
            string ruleId,
            string title,
            string description,
            bool defaultEnabled = true,
            AutoFixPolicy autoFixPolicy = AutoFixPolicy.Safe)
        {
            ModuleType = moduleType;
            RuleId = ruleId;
            Title = title;
            Description = description;
            DefaultEnabled = defaultEnabled;
            AutoFixPolicy = autoFixPolicy;
        }

        public string ModuleType { get; private set; }
        public string RuleId { get; private set; }
        public string Title { get; private set; }
        public string Description { get; private set; }
        public bool DefaultEnabled { get; private set; }
        public AutoFixPolicy AutoFixPolicy { get; private set; }

        public string Key
        {
            get { return ModuleType + "." + RuleId; }
        }
    }
}
