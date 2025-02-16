

namespace MathSim23
{
    public class SRT_RandomLogs : RandomLogManager
    {
        private SRT_ServerDI dep;
        public SRT_RandomLogs(SRT_ServerDI dep) : base(dep)
        {
            this.dep = dep;
            dep.ON_SYMBOLS_DRAWN += OnSymbolDrawn;
        }

        protected void OnSymbolDrawn(bool isBase, WeightLog log, int reel, int row)
        {
            int index = reel + 6 * row;
            if (isBase)
            {
                gameRound.baseStopPositions.Add(index + seperators[0] + log.picked + seperators[0] + log.total);
                return;
            }
            gameRound.freeStopPositions.Add(index + seperators[0] + log.picked + seperators[0] + log.total);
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
