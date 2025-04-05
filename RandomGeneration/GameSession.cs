using System.Collections.Generic;
using System.Text;
/*
 * Vivek Sharma
 * March 2023
 * Version 1
 */

namespace MathSim23
{
    public class GameSession
    {
        public double totalWin;
        public List<GameRound> rounds;
        public List<string> tumblePosBG;
        public List<string> tumblePosFG;
    }
    public struct GameRound
    {
        public bool isUpgradeHappen;
        public List<string> baseStopPositions;
        public List<string> freeStopPositions;
        public string reelSetWeight;//if no weight then simply assign reelset value
        public double win;
        public StringBuilder screenSymbols;
        public string upgradeConditionWeights;
        public string upgradeCountWeights;
        public string upgradeTargetWeights;
    }

    public struct SessionLogDetails
    {
        public string rLog;
        public string screen;
    }

    public struct WeightLog
    {
        public WeightLog(long value,long sum)
        {
            this.total = sum;
            this.picked = value;
        }
        public long picked;
        public long total;
    }
}
