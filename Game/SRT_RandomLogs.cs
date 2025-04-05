

using System;

namespace MathSim23
{
    public class SRT_RandomLogs : RandomLogManager
    {
        private SRT_ServerDI dep;
        public SRT_RandomLogs(SRT_ServerDI dep) : base(dep)
        {
            this.dep = dep;
            dep.ON_SYMBOLS_DRAWN += OnSymbolDrawn;
            dep.ON_TUMBLESYMBOLS_DRAWN += OnTumbleSymbolDrawn;
            dep.UpgradeAciveCondition += UpgradeActive;
            dep.UpgradeCount += UpgradeCount;
            dep.UpgradeTargetSymbol += UpgradeTargetWeight;
            MappingKey.Add(M_Keys.UpgradeCondition, "UCD");
            MappingKey.Add(M_Keys.UpgradeCount, "UC");
            MappingKey.Add(M_Keys.UpgradeTarget, "UT");
        }

        protected void UpgradeActive(WeightLog log)
        {
            gameRound.upgradeConditionWeights = log.picked + seperators[0] + log.total;
        }
        protected void UpgradeCount(WeightLog log)
        {
            gameRound.upgradeCountWeights = log.picked + seperators[0] + log.total;
            gameRound.isUpgradeHappen = true;
        }


        protected void UpgradeTargetWeight(WeightLog log)
        {
            gameRound.upgradeTargetWeights = log.picked + seperators[0] + log.total;
        }

        protected override void StartNewRound()
        {
            base.StartNewRound();
            gameRound.upgradeCountWeights = "";
            gameRound.upgradeConditionWeights = "";
            gameRound.upgradeTargetWeights = "";
            gameRound.isUpgradeHappen = false;
            for (int i = 0; i < gameSession.tumblePosBG.Count; i++)
            {
                gameRound.baseStopPositions.Add(gameSession.tumblePosBG[i]);
            }
            gameSession.tumblePosBG.Clear();
            for (int i = 0; i < gameSession.tumblePosFG.Count; i++)
            {
                gameRound.freeStopPositions.Add(gameSession.tumblePosFG[i]);
            }
            gameSession.tumblePosFG.Clear();
        }
        protected void OnSymbolDrawn(bool isBase, WeightLog log, int reel, int row)
        {
            int index = reel + 7 * row;//fixed here 
            if (isBase)
            {
                gameRound.baseStopPositions.Add(index + seperators[0] + log.picked + seperators[0] + log.total);
                return;
            }
            gameRound.freeStopPositions.Add(index + seperators[0] + log.picked + seperators[0] + log.total);
        }
        protected void OnTumbleSymbolDrawn(bool isBase, WeightLog log, int reel, int row)
        {
            int index = reel + 7 * row;
            if (isBase)
            {
                gameSession.tumblePosBG.Add(index + seperators[0] + log.picked + seperators[0] + log.total);
                return;
            }
            gameSession.tumblePosFG.Add(index + seperators[0] + log.picked + seperators[0] + log.total);
        }


        protected override SessionLogDetails PrintSingleSession(int sNo, GameSession session)
        {
            SessionLogDetails details = new SessionLogDetails();
            string dataLog = "", screenLog = "{\n";
            if (session.rounds.Count == 0)
                return details;
            for (int i = 0; i < session.rounds.Count; i++)
            {
                screenLog += "spin_" + i + ":{\n";
                GameRound round = session.rounds[i];
                if (round.reelSetWeight != "")
                    dataLog += MappingKey[M_Keys.ReelSet] + seperators[0] + round.reelSetWeight + seperators[3];
                if (round.upgradeCountWeights != "")
                    dataLog += MappingKey[M_Keys.UpgradeCount] + seperators[0] + round.upgradeCountWeights + seperators[3];
                if (round.upgradeTargetWeights != "")
                    dataLog += MappingKey[M_Keys.UpgradeTarget] + seperators[0] + round.upgradeTargetWeights + seperators[3];
                if (round.upgradeConditionWeights != "")
                    dataLog += MappingKey[M_Keys.UpgradeCondition] + seperators[0] + round.upgradeConditionWeights + seperators[3];
                for (int j = 0; j < round.baseStopPositions.Count; j++)
                    dataLog += MappingKey[M_Keys.BaseStopPosition] + round.baseStopPositions[j] + (j < (round.baseStopPositions.Count - 1) ? "," : "");
                for (int k = 0; k < round.freeStopPositions.Count; k++)
                    dataLog += MappingKey[M_Keys.FreeStopPosition] + round.freeStopPositions[k] + (k < (round.freeStopPositions.Count - 1) ? "," : "");
                dataLog += seperators[1] + (round.win * coinValue).ToString("0.00") + seperators[2];
                screenLog += round.screenSymbols + "\n";
                screenLog += "}" + ((i == (session.rounds.Count - 1)) ? "" : ",") + "\n";
            }
            screenLog += "}\n";
            screenLog += ("========== end round:" + sNo + "==========");
            dataLog += seperators[1] + (session.totalWin * coinValue).ToString("0.00");
            details.rLog = dataLog;
            details.screen = screenLog;
            return details;
        }
    }
}
