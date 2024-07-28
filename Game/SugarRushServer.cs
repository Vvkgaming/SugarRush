

using System;
using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;

namespace MathSim23.Game
{
    public class SugarRushServer : TumblingClusterServer
    {
        protected SugarRushServerDI dep;
        protected List<List<int>> symbolWeights = new List<List<int>>();
        protected List<List<int>> stackSizeWeights = new List<List<int>>();
        protected List<int> initialFreeSpins = new List<int>();
        public SugarRushServer(SugarRushServerDI dep) : base(dep)
        {
            this.dep = dep;
        }

        public override void ParseXLSX()
        {
            base.ParseXLSX();
            Excel.Application xlApp = (Excel.Application)System.Runtime.InteropServices.Marshal.GetActiveObject("Excel.Application");
            Excel._Workbook xlFile = null;
            try
            {
                xlFile = xlApp.Workbooks[dep.XLFILENAME];
            }
            catch (System.Runtime.InteropServices.COMException e)
            {
                Console.WriteLine("Closing sim. Please open {0} before restarting.", dep.XLFILENAME);
                Console.WriteLine("Press any key to exit." + e);
                Console.ReadKey();
                Environment.Exit(1);
            }

            stopPositions = new int[numberOfReels];
            xlApp.Calculation = Excel.XlCalculation.xlCalculationManual;
            xlFile.Activate();
            Excel.Range range;
            object[,] values;

            range = xlApp.get_Range("InitialFG");
            values = (object[,])range.Value2;

            for (int j = 0; j < values.GetLength(0); j++)
                initialFreeSpins.Add(Convert.ToInt32(values[j + 1, 1]));

            range = xlApp.get_Range("StackSizeData");
            values = (object[,])range.Value2;
            for (int i = 0; i < values.GetLength(1); i++)
            {
                stackSizeWeights.Add(new List<int>());
                for (int j = 0; j < values.GetLength(0); j++)
                    stackSizeWeights[i].Add(Convert.ToInt32(values[j + 1, i + 1]));
            }
            range = xlApp.get_Range("SymbolsWeights");
            values = (object[,])range.Value2;
            for (int i = 0; i < values.GetLength(1); i++)
            {
                symbolWeights.Add(new List<int>());
                for (int j = 0; j < values.GetLength(0); j++)
                    symbolWeights[i].Add(Convert.ToInt32(values[j + 1, i + 1]));
            }
        }

        protected override void InitializeTumbler()
        {
            finder = new ClusterFinder(numberOfReels, slotHeight, new PayoutDataHelper(payoutData));
            for (int i = 3; i < dep.symbols.Length; i++)
            {
                payingSymbols.Add(i);
            }
            tumbler = new SugarTumbler(this.numberOfReels, this.slotHeight, this.EMPTY_ID, new List<string>(), this, dep);
        }

        public override void CalculateSpinResponse()
        {
            if (!IsFreeSpins() && (dep.BONUS_BOOST_FEATURE || dep.BUY_FEATURE))
            {
                isBonusBoostOn = true;
                isBuyFeatureOn = dep.BUY_FEATURE;
            }
            if (!IsFreeSpins())
            {
                totalNumberOfSpinsSIMULATEDinBasegame++;
            }
            if (!IsFreeSpins())
            {
                totalWagers += bet * (isBuyFeatureOn ? buyFeatureBetMultiplier : 1);
                singleSpinWin = 0;
                singleSpinWin_WoCap = 0;
                singleFSWins = 0;
                singleFSWinsWoCap = 0;
                isCapHit = false;
                if (randomLogRequired)
                {
                    dep.ON_NEW_SESSION();
                }
            }
            int num = rnd.Next(1, 3);
            List<int> oddReelWgts = null;
            List<int> evenReelWgts = null;
            //1
            if (!IsFreeSpins())
            {
                oddReelWgts = symbolWeights[num - 1];
                evenReelWgts = symbolWeights[num % 2];
            }
            else
            {
                oddReelWgts = symbolWeights[2 + num - 1];
                evenReelWgts = symbolWeights[2 + num % 2];
            }
            screenSymbols = ComputeScreenSymbolsSR(oddReelWgts, evenReelWgts);
            //if (randomLogRequired)
            //    dep.ADD_DETAILS(screenSymbols, IsFreeSpins());
            tumbler.SetWgts(oddReelWgts, evenReelWgts);
            tumbles = tumbler.Do(true, reelSetsList[currentReelSet], IsFreeSpins(), 1);
            if (tumbles.Count > 0)
            {
                if (IsFreeSpins())
                {
                    freeTumblingTriggerCount++;
                    freeTumblingCount += tumbles.Count;
                }
                else
                {
                    baseTumblingTriggerCount++;
                    baseTumblingCount += tumbles.Count;
                }
            }
            totalWinWoCap = 0;
            totalWin = tumbler.GetWins(tumbles);
            totalWinWoCap = totalWin;
            reelStats[currentReelSet].AddReelData(totalWin);
          //  int scattersOnScreen = 0;
            //for (int i = 0; i < slotHeight; i++)
            //{
            //    for (int j = 0; j < numberOfReels; j++)
            //    {
            //        if (screenSymbols[j][i] == 1)
            //            scattersOnScreen++;
            //    }
            //}
            //TODO total scatters during spin need to calculate in Tumbler
            //ComputeScatterWins(scattersOnScreen);
            singleSpinWin_WoCap += totalWin;
            CapLimit();
            if (IsFreeSpins())
            {
                singleFSWins += totalWin;
                singleFSWinsWoCap += totalWinWoCap;
            }
            if (isCapHit)
            {
                currentFreeSpin = maxFreeSpins;
            }
            singleSpinWin += totalWin;
            if (!IsFreeSpins())
            {
                TotalPays_BGLines.Push(totalWin, true);
                basePayhits.PushPay(totalWin, 1);
                basePayWoCaphits.PushPay(totalWinWoCap, 1);
            }
            //if (tumbler.totalScatterCount > 2)
            //{
            //    if (tumbler.totalScatterCount > 7)
            //        tumbler.totalScatterCount = 7;
            //    if (!IsFreeSpins())
            //        InitFreeSpins(tumbler.totalScatterCount);
            //    else
            //        AwardAdditionalFreeSpins(tumbler.totalScatterCount);
            //}
            if (IsFreeSpins() || initFS)
            {
                currentFreeSpin++;
                if (currentFreeSpin > 1)
                {
                    TotalPays_FGLines.Push(totalWin, true);
                }

                if (IsLastFreeSpin())
                {
                    TotalPays_Freespin.Push(singleFSWins, true);
                    freePayhits.PushPay(singleFSWins, 1);
                    freePayWoCaphits.PushPay(singleFSWinsWoCap, 1);
                }
            }

            if (!IsFreeSpins() || (IsFreeSpins() && IsLastFreeSpin()))
            {
                TotalPays_All.Push(singleSpinWin, true);
                totalPayHits.PushPay(singleSpinWin, 1);
                if (dep.CUMULATIVE_BALANCE_FILE_REQUIRED)
                    balStats.AddSpinBalance(bet, singleSpinWin);
                totalPayWoCapHits.PushPay(singleSpinWin_WoCap, 1);
                if (singleSpinWin > 0)
                    MLHFCount++;
                //record Play Time session data
                if (currentSession_Time < SessionData_NumRuns)
                {
                    if (currentBankRoll_Time >= bet)
                    {
                        currentBankRoll_Time += (int)totalWin - bet;
                        numGamesPlayed_Time++;
                    }
                    else
                    {
                        SessionData_Time.Add(numGamesPlayed_Time);
                        numGamesPlayed_Time = 1;
                        currentBankRoll_Time = BankRoll_PlayTime + (int)singleSpinWin - bet;
                        currentSession_Time++;
                    }
                }

                //record Session Cost data
                if (currentSession_Cost < SessionData_NumRuns)
                {
                    if (numGamesPlayed_Cost < SessionCost_NumSpins)
                    {
                        numGamesPlayed_Cost++;
                        currentBankRoll_Cost += (int)singleSpinWin - bet;
                    }
                    else
                    {
                        SessionData_Cost.Add(BankRoll_SessionCost - currentBankRoll_Cost);
                        numGamesPlayed_Cost = 1;
                        currentBankRoll_Cost = BankRoll_SessionCost + (int)singleSpinWin - bet;
                        currentSession_Cost++;
                    }
                }
            }
            if (singleSpinWin_WoCap > maxPossibleWin)
            {
                maxPossibleWin = singleSpinWin_WoCap;
            }
            totalWins += totalWin;

            if (IsFreeSpins())
            {
                if (currentFreeSpin == 1)
                    baseWins += totalWin;
                else
                    fsWins += totalWin * freeSpinsCurrentMultiplier;
            }

            if (!IsFreeSpins())
            {
                baseWins += totalWin;
            }

            if (IsLastFreeSpin())
            {
                totalfsSpins += maxFreeSpins;
                ResetFreeSpins();
            }
            if (!IsFreeSpins())//Means free spins also lasted
            {
                if (singleSpinWin_WoCap >= (1000 * bet))
                    hit1000x++;
                if (singleSpinWin_WoCap >= (5000 * bet))
                    hit5000x++;
                if (singleSpinWin_WoCap >= (10000 * bet))
                    hit10000x++;
            }
            if (randomLogRequired)
            {
                dep.PUSH_CURRENT_WIN(totalWin);
                dep.ON_NEW_ROUND(false);
            }
        }

        protected List<List<int>> ComputeScreenSymbolsSR(List<int> oddWeights, List<int> evenWeights)
        {
            WeightLog log;
            List<List<int>> computedScreenSymbols = new List<List<int>>();
            for (int i = 0; i < numberOfReels; i++)
            {
                int stackSize = 0;
                computedScreenSymbols.Add(new List<int>());
                int j = 0;
                while (j < 7)
                {
                    List<int> reelWgts = null;
                    if ((i + 1) % 2 == 0)
                        reelWgts = evenWeights;
                    else
                        reelWgts = oddWeights;

                    int currentIdx = GenerateWeightedRandomNumber(symbolsValues, reelWgts, out log);

                    while ((computedScreenSymbols[i].Contains(currentIdx) && currentIdx == 1) || (j > 0 && currentIdx == computedScreenSymbols[i][j - 1]))
                    {
                        currentIdx = GenerateWeightedRandomNumber(symbolsValues, reelWgts, out log);
                    }

                    stackSize = GetStackSize(currentIdx, false);

                    if (IsFreeSpins())
                    {
                        if ((maxFreeSpins - currentFreeSpin) <= 3 && singleFSWins < 100)
                        {
                            int chance = rnd.Next(0, 100);
                            // Win stack
                            if (chance < 90)
                                stackSize = GenerateWeightedRandomNumber(null, stackSizeWeights[4], out log);
                        }
                    }

                    if (currentIdx == 1)  // for scatter
                        stackSize = 1;

                    if (j == 0)
                    {
                        stackSize = rnd.Next(1, stackSize + 1);
                    }

                    while (j < screenSymbols[i].Count && stackSize > 0)
                    {
                        computedScreenSymbols[i].Add(currentIdx);
                        stackSize--;
                        j++;
                    }
                }
            }

            if (IsFreeSpins() && (singleFSWins >= 400 && singleFSWins < 2000) && rnd.Next(0, 100) < 35)
            {
                if ((((maxFreeSpins - currentFreeSpin) == 1) && rnd.Next(0, 100) < 50) || (maxFreeSpins - currentFreeSpin) == 0)
                {
                    int sym = GenerateWeightedRandomNumber(new List<int> { 3, 4 }, new List<int> { 500, 500 }, out log);


                    // Replace all symbols randomly
                    for (int i = 0; i < numberOfReels; i++)
                    {
                        for (int j = 0; j < slotHeight; j++)
                        {

                            if (computedScreenSymbols[i][j] == sym)
                            {
                                int currentId = rnd.Next(0, 7) + 3;

                                while (currentId == sym)
                                {
                                    currentId = rnd.Next(0, 7) + 3;
                                }
                                computedScreenSymbols[i][j] = currentId;
                            }
                        }
                    }

                    int reel = rnd.Next(0, 7);
                    int line = rnd.Next(0, 7);

                    List<int> reelOffset = new List<int>() { -1, 0, 1, 0 };
                    List<int> lineOffset = new List<int>() { 0, -1, 0, 1 };

                    // StartingPointCluster
                    List<int> forceClusterPosition = new List<int>();
                    forceClusterPosition.Add(line * 7 + reel);
                    computedScreenSymbols[reel][line] = sym;

                    List<int> neigboursPositionList = new List<int>();

                    double win = 0;
                    while ((win + singleFSWins) < 2000 && forceClusterPosition.Count < 15)
                    {


                        for (int k = 0; k < 4; k++)
                        {
                            int adjacentReel = reel + reelOffset[k];
                            int adjacentLine = line + lineOffset[k];

                            if (IsAdjacent(adjacentReel, adjacentLine))
                            {
                                int newPos = adjacentLine * 7 + adjacentReel;
                                if (!neigboursPositionList.Contains(newPos) && !forceClusterPosition.Contains(newPos))
                                    neigboursPositionList.Add(newPos);
                            }
                        }

                        int randomPos = neigboursPositionList[rnd.Next(0, neigboursPositionList.Count)];
                        forceClusterPosition.Add(randomPos);
                        neigboursPositionList.Remove(randomPos);

                        reel = randomPos % 7;
                        line = randomPos / 7;
                        computedScreenSymbols[reel][line] = sym;


                        int sumMulti = 0;
                        for (int i = 0; i < forceClusterPosition.Count; i++)
                        {
                            int cellX = forceClusterPosition[i] % 7;
                            int cellY = forceClusterPosition[i] / 7;
                            if (tumbler.cellMultipliers.Count > 0 && tumbler.cellMultipliers[cellX][cellY] > 0)
                            {
                                sumMulti += tumbler.cellMultipliers[cellX][cellY];
                            }
                        }

                        if (sumMulti == 0)
                            sumMulti = 1;

                        win = finder.payoutData.GetPay(sym, forceClusterPosition.Count, 1) * sumMulti;

                    }

                }
            }

            return computedScreenSymbols;
        }

        public override int GetStackSize(int currentIdx, bool isTumble)
        {
            WeightLog log;
            List<int> weights;
            if (IsFreeSpins())
            {
                if (!isTumble)
                    weights = stackSizeWeights[2];    // free Initial Stack
                else
                    weights = stackSizeWeights[3];
            }
            else
            {
                if (!isTumble)
                    weights = stackSizeWeights[0];   // base Initial stack
                else
                    weights = stackSizeWeights[1];
            }

            return GenerateWeightedRandomNumber(null, weights, out log) + 1;
        }

        public bool IsAdjacent(int reel, int line)
        {
            return (reel >= 0 && reel < 7 && line >= 0 && line < 7);
        }
    }
}
