

using System;

namespace MathSim23
{
    public class SRT_ServerDI : CustomServerDI
    {
        public override string XLFILENAME
        {
            get
            {
                return "SRT_V3.0.xlsx";
            }
        }

        public virtual bool UPGRADEFEATURE
        {
            get
            {
                return false;
            }
        }

        public override bool NON_PAYLINES_GAME
        {
            get
            {
                return true;
            }
        }

        public override int MAX_WIN_OAK
        {
            get
            {
                return 15;
            }
        }

        public override int MIN_WIN_OAK
        {
            get
            {
                return 5;
            }
        }

        public override bool HAS_WILD
        {
            get
            {
                return false;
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

        public override int BET
        {
            get
            {
                return 20;
            }
        }

        public override bool PAYOUT_HELPER_REQUIRED
        {
            get
            {
                return false;
            }
        }

        public override string[] REELSETS_POSTFIX
        {
            get
            {
                return new string[] { "BG1", "BGT1", "BG2", "BGT2", "FG1", "FGT1", "FG2", "FGT2", "FG3", "FGT3","BuyFG", "BuyFGT", "BuyBG","BuyBGT"};
            }
        }

        public override string[] symbols
        {
            get
            {
                return new string[] { "Bonus", "FG", "WD", "H1", "H2", "H3", "L1", "L2", "L3", "L4" };
            }
        }


        public override int CAP_LIMIT
        {
            get
            {
                return 25000;
            }
        }

        public override bool BUY_FEATURE
        {
            get
            {
                return false;
            }
        }

    }
}
