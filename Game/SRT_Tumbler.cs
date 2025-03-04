

using System;
using System.Collections.Generic;

namespace MathSim23
{
    public class SRT_Tumbler : Tumbler
    {
        public SRT_Tumbler(int numberOfReels, int slotHeight, int emptyId, List<string> symbolsNames, CustomServer server, CustomServerDI dep) : base(numberOfReels, slotHeight, emptyId, symbolsNames, server, dep)
        {
            for (int i = 0; i < numberOfReels; i++)
            {
                multipliers.Add(new List<int>());
                for (int j = 0; j < slotHeight; j++)
                {
                    multipliers[i].Add(0);
                }
            }
        }

        public override List<TumbleInfo> Do(bool simulationMode, List<List<int>> reelSet, bool isFreeSpins, int gameType)
        {
            List<TumbleInfo> tumbles = new List<TumbleInfo>();

            int[] tumblesIndex = new int[server.stopPositions.Length];
            for (int i = 0; i < tumblesIndex.Length; i++)
                tumblesIndex[i] = server.stopPositions[i] - server.stopOffset;

            totalScatterCount = 0;

            int sc = 0;
            for (int reel = 0; reel < numberOfReels; reel++)
            {
                for (int line = 0; line < slotHeight; line++)
                {
                    if (!server.IsFreeSpins())
                        multipliers[reel][line] = 0;
                    if (server.screenSymbols[reel][line] == 1)
                    {
                        totalScatterCount++;
                        sc++;
                    }
                }
            }

            bool tumble = true;
            TumbleInfo tumbleInfo = null;
            PrintScreen("LANDED:", server.screenSymbols, simulationMode);
            int tumbleNo = 0;
            while (tumble)
            {
                if (tumbleNo == 0 && !server.IsFreeSpins() && server.IsUpgradeSpins())
                {
                    WeightLog log, log1;
                    int symCount = server.GenerateWeightedRandomNumber(server.upgradeWeights[2], server.upgradeWeights[3], out log);
                    int conversionSymbol = server.GenerateWeightedRandomNumber(server.upgradeWeights[4], server.upgradeWeights[5], out log1);
                    if (server.randomLogRequired)
                    {
                        dep.UpgradeCount(log);
                        dep.UpgradeTargetSymbol(log1);
                    }
                    //for(int )
                    //Do Upgrade Spins things
                    for (int i = 0; i < numberOfReels; i++)
                    {
                        for (int j = 0; j < slotHeight; j++)
                        {
                            if (server.screenSymbols[i][j] > (9 - symCount) && server.screenSymbols[i][j] <= 9)
                                server.screenSymbols[i][j] = conversionSymbol;
                        }
                    }
                }
                if (server.randomLogRequired)
                {
                    dep.ADD_DETAILS(server.screenSymbols, server.IsFreeSpins());
                }
                List<WinLineInfo> lines = server.ComputeScreenClusterWins();
                server.screenSymbols = RemoveWinningSymbols(server.screenSymbols, lines);
                tumbleInfo = Tumble(simulationMode, reelSet, isFreeSpins, gameType);
                tumbleInfo.lines = lines;
                for (int w = 0; w < lines.Count; w++)
                {
                    double tempWin = lines[w].win;
                    tumbleInfo.wins += tempWin;
                    if (server.IsFreeSpins())
                        server.freeDistribution.PushData(lines[w].dominatingSymbol, (Math.Min(lines[w].Positions.Length, dep.MAX_WIN_OAK) - 1), tempWin);
                    else
                        server.baseDistribution.PushData(lines[w].dominatingSymbol, (Math.Min(lines[w].Positions.Length, dep.MAX_WIN_OAK) - 1), tempWin);
                }
                server.screenSymbols = Copysymbols(tumbleInfo.merged);
                tumble = tumbleInfo.wins > 0;
                if (tumble)
                    tumbles.Add(tumbleInfo);
                tumbleNo++;
                if (!server.IsFreeSpins() && server.IsUpgradeSpins())
                {
                    if((server.currentUpgradeSpins+1) > server.maxUpgradeSpins)
                    {
                        server.ResetUpgradeSpins();
                    }
                }
                if (server.randomLogRequired)
                {
                    //if (!tumble)
                    //{
                    //    tumbleInfo.wins += scatterWins;//Just to add ir in Random log other than that It is not useful
                    //}
                    dep.PUSH_CURRENT_WIN(tumbleInfo.wins);
                    dep.ON_NEW_ROUND();
                }
            }
            return tumbles;
        }


        protected override List<List<int>> RemoveWinningSymbols(List<List<int>> screenSymbols, List<WinLineInfo> lines)
        {
            List<List<int>> screen = Copysymbols(screenSymbols);

            for (int i = 0; i < lines.Count; i++)
            {
                WinLineInfo winLine = lines[i];
                for (int p = 0; p < winLine.Positions.Length; p++)
                {
                    int position = winLine.Positions[p];
                    int reel = position / numberOfReels;
                    int line = position % numberOfReels;
                    screen[line][reel] = EMTPY_ID;
                    if (multipliers[line][reel] == 0)
                        multipliers[line][reel] = 1;
                    else
                    {
                        multipliers[line][reel] *= 2;
                        multipliers[line][reel] = Math.Min(multipliers[line][reel], 1024);
                    }
                }
            }

            return screen;
        }
        protected override List<List<int>> ComputeTumbleScreenSymbols(List<List<int>> symbols, int[] stopPositions, List<List<int>> reelSet)
        {
            List<int> emptySpaces = new List<int>();

            int reel = 0;
            int line = 0;

            for (reel = 0; reel < symbols.Count; reel++)
            {
                emptySpaces.Add(0);
                for (line = 0; line < symbols[reel].Count; line++)
                    if (symbols[reel][line] == EMTPY_ID)
                        emptySpaces[reel]++;
            }

            List<List<int>> screen = new List<List<int>>();
            WeightLog log;
            for (reel = 0; reel < emptySpaces.Count; reel++)
            {
                screen.Add(new List<int>());

                int toAdd = emptySpaces[reel];
                int totalNew = emptySpaces[reel];
                while (toAdd > 0)
                {
                    toAdd--;
                    //TODO need to pick symbp
                    int val = server.GenerateWeightedRandomNumber(null, reelSet[reel], out log);
                    int newSymbol = val == 0 ? 1 : val + 2;
                    if (server.randomLogRequired)
                        dep.ON_TUMBLESYMBOLS_DRAWN(!server.IsFreeSpins(), log, reel, totalNew - toAdd - 1);
                    screen[reel].Add(newSymbol);
                    if (newSymbol == 1)
                    {
                        totalScatterCount++;
                    }
                }

                screen[reel].Reverse();
            }

            return screen;
        }


    }
}
