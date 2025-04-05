

using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace MathSim23
{
    public class SRT_Server : TumblingClusterServer
    {
        private List<List<int>> buySCDetails = new List<List<int>>();
        private List<List<int>> buyReelWeights = new List<List<int>>();
        private SRT_ServerDI dep;
        private int upgradeWinsRequired = 0;
        private double upgradeCount = 0;
        private int upgradeSession = 0;
        private List<int> initialSpins = new List<int>();
        private List<int> buyScWeights = new List<int>();
        public SRT_Server(SRT_ServerDI dep) : base(dep)
        {
            this.dep = dep;
        }
        //Upgrade Spins


        protected virtual bool IsLastUpgradeSpins()
        {
            return currentUpgradeSpins > maxUpgradeSpins;
        }
        protected void SetUpgradeSpins()
        {
            currentUpgradeSpins = 1;
            currentUpgradeWinsCount = 0;
            maxUpgradeSpins = 3;
            upgradeSession++;
        }

        public override void ResetUpgradeSpins()
        {
            WeightLog log;
            currentUpgradeSpins = 0;
            currentUpgradeWinsCount = 0;
            upgradeWinsRequired = GenerateWeightedRandomNumber(upgradeWeights[0], upgradeWeights[1], out log);
            if (randomLogRequired)
                dep.UpgradeAciveCondition(log);
        }

        protected override void ParseReelSets(Excel.Application xlApp)
        {
            Excel.Range range;
            object[,] values;
            //Parsing Reel Set here all
            for (int p = 0; p < dep.REELSETS_POSTFIX.Length; p++)
            {
                reelSetsList.Add(new List<List<int>>());
                reelStats.Add(new ReelWiseStats(dep.REELSETS_POSTFIX[p]));
                range = xlApp.get_Range("Reel_" + dep.REELSETS_POSTFIX[p]);
                values = (object[,])range.Value2;
                for (int i = 0; i < values.GetLength(1); i++)
                {
                    reelSetsList[p].Add(new List<int>());
                    for (int j = 0; j < values.GetLength(0); j++)
                    {
                        int temp = Convert.ToInt32(values[(j + 1), i + 1]);
                        reelSetsList[p][i].Add(temp);
                    }
                }
            }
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

            xlApp.Calculation = Excel.XlCalculation.xlCalculationManual;
            xlFile.Activate();
            Excel.Range range;
            object[,] values;
            range = xlApp.get_Range("WinsToUpgrade");
            values = (object[,])range.Value2;
            int vertical = values.GetLength(0);
            for (int i = 0; i < 2; i++)
            {
                upgradeWeights.Add(new List<int>());
                for (int j = 0; j < vertical; j++)
                    upgradeWeights[i].Add(Convert.ToInt32(values[j + 1, 1 + i]));
            }


            for (int i = 0; i < (fsThreshold.Count + 1); i++)
            {
                range = xlApp.get_Range("FG_Reel_Selection" + i);
                values = (object[,])range.Value2;
                freeReelSelectionWeights.Add(new List<int>());
                for (int j = 0; j < values.GetLength(0); j++)
                    freeReelSelectionWeights[i].Add(Convert.ToInt32(values[j + 1, 1]));
            }

            range = xlApp.get_Range("UpgradeSymbolsCount");
            values = (object[,])range.Value2;
            vertical = values.GetLength(0);
            for (int i = 0; i < 2; i++)
            {
                upgradeWeights.Add(new List<int>());
                for (int j = 0; j < vertical; j++)
                    upgradeWeights[upgradeWeights.Count - 1].Add(Convert.ToInt32(values[j + 1, i + 1]));
            }

            range = xlApp.get_Range("BuyReelSelection");
            values = (object[,])range.Value2;
            vertical = values.GetLength(0);
            int horizontal = values.GetLength(1);
            for (int i = 0; i < horizontal; i++)
            {
                buyReelWeights.Add(new List<int>());
                for (int j = 0; j < vertical; j++)
                    buyReelWeights[buyReelWeights.Count - 1].Add(Convert.ToInt32(values[j + 1, i + 1]));
            }


            range = xlApp.get_Range("Buy_SC_Pattern");
            values = (object[,])range.Value2;
            vertical = values.GetLength(0);
            horizontal = values.GetLength(1);
            for (int i = 0; i < vertical; i++)
            {
                buySCDetails.Add(new List<int>());
                for (int j = 0; j < horizontal; j++)
                    buySCDetails[buySCDetails.Count - 1].Add(Convert.ToInt32(values[i + 1, j + 1]));
            }

            range = xlApp.get_Range("BuySCWeights");
            values = (object[,])range.Value2;
            vertical = values.GetLength(0);
            for (int i = 0; i < vertical; i++)
            {
                buyScWeights.Add(Convert.ToInt32(values[i + 1, 1]));
            }



            range = xlApp.get_Range("InitialFG");
            values = (object[,])range.Value2;
            vertical = values.GetLength(0);
            for (int i = 0; i < vertical; i++)
            {
                initialSpins.Add(Convert.ToInt32(values[i + 1, 1]));
            }


            range = xlApp.get_Range("ConversionWeights");
            values = (object[,])range.Value2;
            vertical = values.GetLength(0);
            for (int i = 0; i < 2; i++)
            {
                upgradeWeights.Add(new List<int>());
                for (int j = 0; j < vertical; j++)
                    upgradeWeights[upgradeWeights.Count - 1].Add(Convert.ToInt32(values[j + 1, i + 1]));
            }

            WeightLog log;
            upgradeWinsRequired =  dep.UPGRADEFEATURE ? 0 : GenerateWeightedRandomNumber(upgradeWeights[0], upgradeWeights[1], out log);
        }

        protected override void InitializeTumbler()
        {
            tumbler = new SRT_Tumbler(this.numberOfReels, this.slotHeight, this.EMPTY_ID, new List<string>(), this, this.dep);
            fsThreshold = new List<double>() { 15, 100 };
            purchaseFsThreshold = new List<double>() { 15, 96 };//10, 95
        }

        public override void DebugLogSheet(long sampleSize, string diffs)
        {
            base.DebugLogSheet(sampleSize, diffs);
            StreamWriter outFile = new StreamWriter(dep.TXTFILE + dep.GAME_NAME + ".txt");
            AddBasicStats(outFile, sampleSize);
            outFile.WriteLine();
            AddReelWiseStats(outFile, true, sampleSize);
            outFile.WriteLine();
            PrintCapLimits(outFile, sampleSize);
            DebugAndWriteStats("Avg. Tumbling in BG " + (baseTumblingCount / baseTumblingTriggerCount).ToString("0.00"), outFile);
            DebugAndWriteStats("Avg. Tumbling in FG " + (freeTumblingCount / freeTumblingTriggerCount).ToString("0.00"), outFile);
            if (upgradeSession > 0)
                DebugAndWriteStats("UpgradeSpins Odds " + (sampleSize / upgradeSession).ToString("0.00"), outFile);
            outFile.WriteLine();
            AddHistrogram(outFile, sampleSize);
        }

        protected void DebugAndWriteStats(string msg, StreamWriter outFile)
        {
            Console.WriteLine(msg);
            outFile.WriteLine(msg);
        }


        public override List<WinLineInfo> ComputeScreenClusterWins()
        {
            List<WinLineInfo> lineWins = new List<WinLineInfo>();
            int id = 1;
            for (int i = 0; i < payingSymbols.Count; i++)
            {
                List<List<int>> islands = finder.FindFor(payingSymbols[i], screenSymbols, workingLevel);
                for (int j = 0; j < islands.Count; j++)
                {
                    WinLineInfo linewin = new WinLineInfo();
                    linewin.containsWild = false;
                    linewin.dominatingSymbol = payingSymbols[i];
                    linewin.Id = id;
                    linewin.Positions = islands[j].ToArray();
                    double mul = ApplyLineOrWaysWiseWildMultiplier(linewin);
                    linewin.win = finder.payoutData.GetPay(linewin.dominatingSymbol, linewin.Positions.Length, workingLevel);
                    linewin.win *= mul;
                    lineWins.Add(linewin);
                    id++;
                }
            }

            if (!IsFreeSpins() && !IsUpgradeSpins() && lineWins.Count > 0)
            {
                currentUpgradeWinsCount++;
            }
            return lineWins;
        }

        protected override List<List<int>> ComputeScreenSymbols(List<List<int>> reelSymbolsList)
        {
            WeightLog log;
            List<List<int>> computedScreenSymbols = new List<List<int>>();
            for (int i = 0; i < screenSymbols.Count; i++)
            {
                computedScreenSymbols.Add(new List<int>());
                for (int j = 0; j < screenSymbols[i].Count; j++)
                {
                    int currentIdx = GenerateWeightedRandomNumber(null, reelSymbolsList[i], out log);
                    if (randomLogRequired)
                        dep.ON_SYMBOLS_DRAWN(!IsFreeSpins(), log, i, j);
                    computedScreenSymbols[i].Add(currentIdx == 0 ? 1 : currentIdx + 2);
                }
            }

            return computedScreenSymbols;
        }

        protected override double ApplyLineOrWaysWiseWildMultiplier(WinLineInfo detail)
        {
            int multipier = 0;
            for (int i = 0; i < detail.Positions.Length; i++)
            {
                int reelIdx = detail.Positions[i] % numberOfReels;
                int reelPosIdx = detail.Positions[i] / numberOfReels;
                multipier += tumbler.multipliers[reelIdx][reelPosIdx] > 1 ? tumbler.multipliers[reelIdx][reelPosIdx] : 0;
            }
            return multipier == 0 ? 1 : multipier;
        }

        public override void PrintPartialRTP(long roundNo, long sampleSize)
        {
            Console.WriteLine("{0} of 10: {1:p5}  {2:n1} {3:p5} {4:p5} {5:n0} ", roundNo / (sampleSize / 10), TotalPays_All.Mean() / (bet), ((maxPossibleWin) / (bet)), (TotalPays_BGLines.Mean() / bet), (TotalPays_Freespin.Mean() / bet), capHit);
        }


        public override void CalculateSpinResponse()
        {
            if (!IsFreeSpins() && (dep.BONUS_BOOST_FEATURE || dep.BUY_FEATURE))
            {
                isBonusBoostOn = true;
                isBuyFeatureOn = dep.BUY_FEATURE;
            }
            if (!IsFreeSpins() && !IsUpgradeSpins())
            {
                totalNumberOfSpinsSIMULATEDinBasegame++;
            }
            if (!IsFreeSpins() && !IsUpgradeSpins())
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
            WeightLog log;
            if (isBonusBoostOn)
            {
                isBonusBoostOn = false;
                ChangeReelSet(12);
                screenSymbols = ComputeScreenSymbols(currentReelSymbols);
                List<int> fgPattern = buySCDetails[GenerateWeightedRandomNumber(null, buyScWeights, out log)];
                for (int i = 0; i < numberOfReels; i++)
                {
                    if (fgPattern[i] == 1)
                    {
                        int rndHgt = rnd.Next(0, slotHeight);
                        screenSymbols[i][rndHgt] = 1;
                    }
                }
            }
            else
            {
                if (!IsFreeSpins())
                    ChangeReelSet(GenerateWeightedRandomNumber(null, baseReelSelectionWeights, out log) * 2);//0,2,
                else
                {
                    int index = GetFSSelectionIndex(isBuyFeatureOn ? purchaseFsThreshold : fsThreshold);
                    ChangeReelSet(4 + GenerateWeightedRandomNumber(null, isBuyFeatureOn ? buyReelWeights[index] : freeReelSelectionWeights[index], out log) * 2);
                }
                screenSymbols = ComputeScreenSymbols(currentReelSymbols);
            }
            if (randomLogRequired)
                dep.PUSH_REEL_SETS(log);//0 means no weight
            tumbles = tumbler.Do(true, reelSetsList[currentReelSet + 1], IsFreeSpins(), 1);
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
            reelStats[currentReelSet].AddReelData(totalWin, tumbler.totalScatterCount);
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
            //if (!IsFreeSpins())
            //    tumbler.totalScatterCount = GenerateWeightedRandomNumber(null, new List<int>() { 930, 66, 4, 1, 1 }, out log) + 3;
            if (!IsFreeSpins())
            {
                if (!IsUpgradeSpins() && currentUpgradeWinsCount >= upgradeWinsRequired)
                {
                    SetUpgradeSpins();
                }
                else
                {
                    if (IsUpgradeSpins())
                    {
                        currentUpgradeSpins++;
                    }
                    else
                    {
                        if (dep.UPGRADEFEATURE)
                            upgradeWinsRequired = 0;
                    }
                }
            }
            if (tumbler.totalScatterCount > 2)
                if (!IsFreeSpins())
                    InitFreeSpins(tumbler.totalScatterCount);
                else
                    AwardAdditionalFreeSpins(tumbler.totalScatterCount);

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
        }

        protected override void InitFreeSpins(int numberOfScatters)
        {
            numberOfScatters = Math.Min(numberOfScatters, 7);
            initFS = true;
            for (int reel = 0; reel < numberOfReels; reel++)
            {
                for (int line = 0; line < slotHeight; line++)
                {
                    tumbler.multipliers[reel][line] = 0;
                }
            }
            currentFreeSpin = 0;
            maxFreeSpins = initialSpins[numberOfScatters - 3];
            freeSpinsCurrentMultiplier = 1;
            freeSpinsTotalMultiplier = 1;
            freeSpinCurrentWin = 0;
            freeSpinTotalWinMultiplied = 0;
            freeSpinsSessions++;
            fsInitWin = totalWin;
        }

        protected override void AwardAdditionalFreeSpins(int numberOfScatters)
        {
            numberOfScatters = Math.Min(numberOfScatters, 7);
            maxFreeSpins += initialSpins[numberOfScatters - 3];
            additionalFS++;
        }
    }
}
