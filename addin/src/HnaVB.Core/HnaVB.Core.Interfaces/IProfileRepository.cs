using System.Collections.Generic;
using HnaVB.Core.Enums;
using HnaVB.Core.Models;
using HnaVB.Core.Personalization;

namespace HnaVB.Core.Interfaces
{
	public interface IProfileRepository
	{
		List<ProfileModel> GetAllProfiles();

		ProfileModel GetProfile(string profileId);

		ProfileModel GetDefaultProfile(RulePackType rulePack);

		void SaveProfile(ProfileModel profile);

		UserPersonalization LoadPersonalization();

		void SavePersonalization(UserPersonalization personalization);

		void ResetToDefaults();
	}
}
