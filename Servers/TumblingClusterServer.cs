
using MathSim23.Game;
using System;
using System.Collections.Generic;
using Excel = Microsoft.Office.Interop.Excel;

/*
 * Vivek Sharma
 * December 2023
 * Version 1
 */
namespace MathSim23
{
    public class TumblingClusterServer : ClusterServer
    {
        private CustomServerDI dep;
        public TumblingClusterServer(CustomServerDI dep) : base(dep)
        {
            this.dep = dep;
        }

        protected SugarTumbler tumbler = null;
        protected int EMPTY_ID = 20;
        public List<TumbleInfo> tumbles = new List<TumbleInfo>();

        public double baseTumblingCount = 0, baseTumblingTriggerCount = 0;
        public double freeTumblingCount = 0, freeTumblingTriggerCount = 0;

        public override void ParseXLSX()
        {
            //base.ParseXLSX();
            reelSetsList = new List<List<List<int>>>();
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
            ParseReelSets(xlApp);
            capLimit = dep.CAP_LIMIT;
            range = xlApp.get_Range(dep.PAYTABLE_KEY);
            ParsePayoutData(range);
            if (!dep.NON_PAYLINES_GAME)
            {
                range = xlApp.get_Range(dep.PAYLINES);
                ParsePaylines(range);
            }
            //Theoretical RTPs
            range = xlApp.get_Range(dep.T_GameRTP);
            tGameRTP = range.Value2;
            range = xlApp.get_Range(dep.B_GameRTP);
            tBaseWaysRTP = range.Value2;
            range = xlApp.get_Range(dep.F_GameRTP);
            tFreespinRTP = range.Value2;
            range = xlApp.get_Range("tFreespinMean");
            tFreespinMean = range.Value2;

            if (dep.PAYOUT_HELPER_REQUIRED)
            {
                payoutDataHelper = new PayoutDataHelper(payoutData);
            }

            if (dep.BUY_FEATURE)
                Console.WriteLine("************************************** BUY Feature **************************************");


            if (dep.BONUS_BOOST_FEATURE)
                Console.WriteLine("************************************** BONUS Feature **************************************");


            if (!dep.BONUS_BOOST_FEATURE && !dep.BUY_FEATURE)
                Console.WriteLine("************************************** Regular Game **************************************");
            InitializeTumbler();
        }

        protected virtual void InitializeTumbler()
        {
            tumbler = new SugarTumbler(this.numberOfReels, this.slotHeight, this.EMPTY_ID, new List<string>(), this, this.dep);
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
            ChangeReelSet(0);
            if (randomLogRequired)
                dep.PUSH_REEL_SETS(new WeightLog(currentReelSet, 0));//0 means no weight
            GenerateStopPositions();
            screenSymbols = ComputeScreenSymbols(currentReelSymbols);
            if (randomLogRequired)
                dep.ADD_DETAILS(screenSymbols, IsFreeSpins());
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
            int scattersOnScreen = 0;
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
            if (scattersOnScreen > 2)
                if (!IsFreeSpins())
                    InitFreeSpins(scattersOnScreen);
                else
                    AwardAdditionalFreeSpins(scattersOnScreen);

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
    }
}
