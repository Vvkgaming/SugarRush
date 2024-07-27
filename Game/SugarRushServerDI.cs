

namespace MathSim23.Game
{
    public class SugarRushServerDI : CustomServerDI
    {

        public override string XLFILENAME
        {
            get
            {
                return "SugarRush.xlsx";
            }
        }

        public override bool PAYOUT_HELPER_REQUIRED
        {
            get
            {
                return true;
            }
        }

        public override int MIN_WIN_OAK
        {
            get
            {
                return 5;
            }
        }

        public override int MAX_WIN_OAK
        {
            get
            {
                return 15;
            }
        }

        public override bool HAS_WILD
        {
            get
            {
                return false;
            }
        }

        public override int BET
        {
            get
            {
                return 20;
            }
        }

        public override bool NON_PAYLINES_GAME
        {
            get
            {
                return true;
            }
        }

        public override int TOTAL_REELS
        {
            get
            {
                return 7;
            }
        }

        public override int REEL_HEIGHT
        {
            get
            {
                return 7;
            }
        }

        public override string[] REELSETS_POSTFIX
        {
            get
            {
                return new string[] { "BG" };
            }
        }

        public override string[] symbols
        {
            get
            {
                return new string[] { "Bonus", "FG", "WD", "H1", "H2", "H3", "H4", "L1", "L2", "L3" };
            }
        }
    }
}
