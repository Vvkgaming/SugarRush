using System;
using System.Collections.Generic;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;

namespace MathSim23.Game
{
    public class SugarTumbler : Tumbler
    {
        List<int> oddReelWgts = null;
        List<int> evenReelWgts = null;
        public List<List<int>> cellMultipliers = null;
        public List<List<int>> multipliersBeforeDrop = null;
        public List<List<int>> initialWinCount = null;
        public SugarTumbler(int numberOfReels, int slotHeight, int emptyId, List<string> symbolsNames, CustomServer server,CustomServerDI dep) : base(numberOfReels, slotHeight, emptyId, symbolsNames, server,dep)
        {
            this.numberOfReels = numberOfReels;
            this.slotHeight = slotHeight;
            this.EMTPY_ID = emptyId;
            this.server = server;
            this.dep = dep;
        }

        public void SetWgts(List<int> oddReelsWgts, List<int> evenReelWgts)
        {
            this.oddReelWgts = oddReelsWgts;
            this.evenReelWgts = evenReelWgts;
        }

        public List<List<int>> AddMultipliersValue(List<List<int>> symbols)
        {
            List<List<int>> screen = new List<List<int>>();
            int tempvalue = 0;
            for (int reel = 0; reel < symbols.Count; reel++)
            {
                screen.Add(new List<int>());
                for (int line = 0; line < symbols[reel].Count; line++)
                {
                    if (symbols[reel][line] == 2)
                    {
                        tempvalue = -EMTPY_ID;

                    }
                    else
                    {
                        tempvalue = -EMTPY_ID;
                    }
                    screen[reel].Add(tempvalue);
                }
            }

            return screen;
        }

        public List<List<int>> AddInitialCount(List<List<int>> symbols)
        {
            List<List<int>> screen = new List<List<int>>();
            int tempvalue = 0;
            for (int reel = 0; reel < symbols.Count; reel++)
            {
                screen.Add(new List<int>());
                for (int line = 0; line < symbols[reel].Count; line++)
                {
                    screen[reel].Add(tempvalue);
                }
            }

            return screen;
        }


        public List<TumbleInfo> Do(bool simulationMode, List<List<int>> reelSet, bool isFreeSpins, int gameType, int currentFreeSpin = 0)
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
                    if (server.screenSymbols[reel][line] == 1)
                    {
                        totalScatterCount++;
                        sc++;
                    }
                }
            }

            bool tumble = true;
            TumbleInfo tumbleInfo = null;

            if ((isFreeSpins && currentFreeSpin == 1) || !isFreeSpins)
            {
                cellMultipliers = AddMultipliersValue(server.screenSymbols);
                initialWinCount = AddInitialCount(server.screenSymbols);
            }

            PrintScreen("LANDED:", server.screenSymbols, simulationMode);

            while (tumble)
            {

                //if (tumbles.Count == 0)
                //{
                //    cellMultipliers = AddMultipliersValue(server.screenSymbols);
                //}
                //else
                if (server.randomLogRequired)
                    dep.ADD_DETAILS(server.screenSymbols, server.IsFreeSpins());

                if (tumbles.Count > 0 && !isFreeSpins)
                {
                    cellMultipliers = Copysymbols(tumbles[tumbles.Count - 1].multipliers);
                }

                //Use for Line Tumbling
                List<WinLineInfo> lines = server.ComputeScreenClusterWins();

                server.screenSymbols = RemoveWinningSymbols(server.screenSymbols, lines);

                for (int i = 0; i < lines.Count; i++)
                {
                    for (int j = 0; j < lines[i].Positions.Length; j++)
                    {

                        int position = lines[i].Positions[j];
                        int line = (position / numberOfReels);
                        int reel = position % numberOfReels;

                        int multiValue = 0;



                        if (!isFreeSpins)
                        {
                            if (tumbles.Count > 0 && tumbles[tumbles.Count - 1].multipliers[reel][line] > 0)
                            {
                                multiValue = tumbles[tumbles.Count - 1].multipliers[reel][line] * 2;
                            }
                            else
                            {
                                initialWinCount[reel][line]++;
                                if (initialWinCount[reel][line] == 2)
                                    multiValue = 2;
                            }
                        }
                        else
                        {
                            // if (line == 3 && reel == 3)
                            //  {
                            if (cellMultipliers[reel][line] > 0)
                            {
                                multiValue = cellMultipliers[reel][line] * 2;
                            }
                            else
                            {

                                initialWinCount[reel][line]++;
                                if (initialWinCount[reel][line] == 2)
                                    multiValue = 2;
                            }
                            // }
                        }
                        if (multiValue > 128)
                        {
                            multiValue = 128;
                        }
                        if (multiValue > 0)
                            cellMultipliers[reel][line] = multiValue;
                    }

                }




                multipliersBeforeDrop = Copysymbols(cellMultipliers);
                tumbleInfo = Tumble(simulationMode, reelSet, isFreeSpins, gameType, tumbles.Count);

                tumbleInfo.multipliersBeforeDroping = Copysymbols(multipliersBeforeDrop);
                tumbleInfo.multipliers = Copysymbols(cellMultipliers);


                tumbleInfo.lines = lines;
                for (int w = 0; w < lines.Count; w++)
                    tumbleInfo.wins += lines[w].win;
                server.screenSymbols = Copysymbols(tumbleInfo.merged);
                tumble = tumbleInfo.wins > 0;
                if (tumble)
                    tumbles.Add(tumbleInfo);

                //  tumble = false;
                if (server.randomLogRequired)
                {
                    dep.PUSH_CURRENT_WIN(tumbleInfo.wins);
                    dep.ON_NEW_ROUND(tumble);
                }
            }

            //XT.SetObject(Vars.Tumbles, tumbles);

            return tumbles;
        }

        protected TumbleInfo Tumble(bool simulationMode, List<List<int>> reelSet, bool isFreeSpins, int gameType, int tumbleCount)
        {
            TumbleInfo tumbleInfo = new TumbleInfo();

            PrintScreen("HOLES:", server.screenSymbols, simulationMode);
            if (!simulationMode)
                tumbleInfo.withHoles = Copysymbols(server.screenSymbols);

            List<List<MoveInfo>> dropMoves = DropSymbolsInBoard(server.screenSymbols);
            server.screenSymbols = SettleSymbols(server.screenSymbols, dropMoves);
            PrintScreen("SETTLED:", server.screenSymbols, simulationMode);

            tumbleInfo.dropMoves = dropMoves;
            tumbleInfo.settled = Copysymbols(server.screenSymbols);

            List<List<int>> tumbleSymbols = ComputeTumbleScreenSymbols(server.screenSymbols, server.stopPositions, reelSet, isFreeSpins, tumbleCount);


            PrintScreen("TO TUMBLE SPIN:", tumbleSymbols, simulationMode);
            server.screenSymbols = MergeTumbleSymbols(tumbleSymbols, server.screenSymbols);
            PrintScreen("MERGED SYMBOLS:", server.screenSymbols, simulationMode);

            tumbleInfo.merged = Copysymbols(server.screenSymbols);
            List<List<MoveInfo>> tumbleMoves = DropFreshSymbolsInBoard(tumbleSymbols);
            tumbleInfo.tumbleMoves = tumbleMoves;

            return tumbleInfo;
        }

        public int TotalMultiplier()
        {
            int mul = 0;
            for (int i = 0; i < cellMultipliers.Count; i++)
            {
                for (int j = 0; j < cellMultipliers[0].Count; j++)
                {
                    if (cellMultipliers[j][i] > 0)
                        mul += cellMultipliers[j][i];
                }
            }

            return mul;
        }

        protected List<List<int>> ComputeTumbleScreenSymbols(List<List<int>> symbols, int[] stopPositions, List<List<int>> reelSet, bool isFreeSpins, int tumbleCount)
        {

            List<List<int>> screen = new List<List<int>>();


            int reel = 0;
            int line = 0;
            int totalMultCount = TotalMultiplier();
            List<int> reelOffset = new List<int>() { -1, 0, 1, 0 };
            List<int> lineOffset = new List<int>() { 0, -1, 0, 1 };

            for (reel = 0; reel < symbols.Count; reel++)
            {
                screen.Add(new List<int>());
                for (line = symbols[reel].Count - 1; line >= 0;)
                {
                    if (symbols[reel][line] != 20)
                    {
                        line--;
                        continue;
                    }

                    int sym = -1;
                    int freeMult = 180;
                    int baseMulti = 24;

                    List<int> reelWgts;
                    if ((reel + 1) % 2 == 0)
                        reelWgts = evenReelWgts;
                    else
                        reelWgts = oddReelWgts;

                    List<int> neigboursList = new List<int>();


                    if (totalMultCount > (isFreeSpins ? freeMult : baseMulti))
                    {
                        int chance = server.rnd.Next(0, 100);
                        if ((chance < 80 && isFreeSpins) || (chance < 30 && !isFreeSpins))
                        {
                            for (int k = 0; k < 4; k++)
                            {
                                int adjacentReel = reel + reelOffset[k];
                                int adjacentLine = line + lineOffset[k];
                                if (IsAdjacent(adjacentReel, adjacentLine))
                                {
                                    if (symbols[adjacentReel][adjacentLine] != EMTPY_ID)
                                        neigboursList.Add(symbols[adjacentReel][adjacentLine]);
                                }
                            }
                        }
                    }
                    else
                    {

                        if (tumbleCount < 3)
                        {
                            int freeChance = 180;
                            int baseChance = 312;
                            int num = server.rnd.Next(0, 1000);
                            if (num < (isFreeSpins ? freeChance : baseChance))
                            {
                                for (int k = 0; k < 4; k++)
                                {
                                    int adjacentReel = reel + reelOffset[k];
                                    int adjacentLine = line + lineOffset[k];

                                    if (IsAdjacent(adjacentReel, adjacentLine) && symbols[adjacentReel][adjacentLine] != 1 && symbols[adjacentReel][adjacentLine] != 20)
                                    {
                                        //    if (!neigboursList.Contains(symbols[adjacentReel][adjacentLine]))
                                        neigboursList.Add(symbols[adjacentReel][adjacentLine]);
                                    }
                                }

                                //    neigboursList = new List<int> { 5, 6, 7 };

                                if (neigboursList.Count > 0)
                                {
                                    int current = neigboursList[server.rnd.Next(0, neigboursList.Count)];
                                    sym = current;

                                    //if (tumbleCount == 0)
                                    //    server.count++;    // Cascade 1 count
                                }
                            }
                        }

                    }
                    WeightLog log;
                    if (sym == -1)
                    {
                        int currentIdx = server.GenerateWeightedRandomNumber(server.symbolsValues, reelWgts, out log);
                        while ((neigboursList.Count > 0 && neigboursList.Contains(currentIdx)) || (symbols[reel].Contains(currentIdx) && currentIdx == 1) || (line > 0 && currentIdx == symbols[reel][line - 1]))
                        {
                            currentIdx = server.GenerateWeightedRandomNumber(server.symbolsValues, reelWgts, out log);
                        }
                        sym = currentIdx;
                    }

                    int stackSize = server.GetStackSize(sym, true);

                    if (sym == 1)
                        stackSize = 1;

                    while (line >= 0 && stackSize > 0)
                    {
                        symbols[reel][line] = sym;
                        //  screen[reel].Add(sym);
                        line--;
                        stackSize--;
                    }
                    screen[reel].Reverse();
                }
            }


            //for (reel = 0; reel < symbols.Count; reel++)
            //{
            //    for (line =0;line < symbols.Count;line++)
            //    {
            //        if (settledSymbols[reel][line] == EMTPY_ID) 
            //        {
            //            screen[reel].Add(symbols[reel][line]);
            //            symbols[reel][line] = EMTPY_ID;
            //        }
            //    }
            //}


            return screen;
        }

        public bool IsAdjacent(int reel, int line)
        {
            return (reel >= 0 && reel < 7 && line >= 0 && line < 7);
        }
    }
}
