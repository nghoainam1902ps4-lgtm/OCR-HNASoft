using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.Core.Personalization;

namespace HnaVB.Core.Interfaces
{
	public interface IRuleEngine
	{
		ProfileModel ActiveProfile { get; }

		UserPersonalization Personalization { get; }

		void SetActiveProfile(string profileId);

		void SetActiveProfile(RulePackType rulePack);

		ProfileModel BuildProfileFor(RulePackType rulePack, string preferredConfigId = null);

		RulePackType DetectRulePack(string sampleText);

		RulePackDetectionResult DetectRulePackDetailed(string sampleText);

		SemanticRole ClassifyParagraph(string text, int paragraphIndex, int totalParagraphs, bool isInTable);

		ComponentStyle GetComponentStyle(SemanticRole role);

		void UpdatePersonalization(UserPersonalization personalization);
	}
}
