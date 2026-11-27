"""Delay-reason rules (GUESS), learned from the hand-assigned reasons in GAP Analysis Apr22~May22.

Generated automatically: a decision tree, 12 levels deep, trained on the 16,902 late in-scope jobs
of Apr-22 and May-22. Tested on a month it had not seen, it picks the same reason as the person
about 86% of the time. `f` holds the job's numbers built by gap_process.reason_features():
each delay step in days, Age, job closer status, which dates exist, appointment waits, etc.
Returns '' for jobs the original left without a reason.
"""


def guess_reason(f):
    if f['has Part Request date'] <= 0.5:
        if f['is Exchange'] <= 0.5:
            if f['Estimate Processing Delay'] <= 2.308:
                if f['Begin Repair Delay'] <= 1.7:
                    if f['is NPU'] <= 0.5:
                        return 'Repair Compeletion Delay'  # 49 jobs, 86% right
                    else:
                        if f['Estimate Creation Delay'] <= 2.35:
                            return ''  # 446 jobs, 99% right
                        else:
                            return 'ASC Created Delay Estimate'  # 14 jobs, 50% right
                else:
                    if f['Booked after appointment'] <= -4.898:
                        return ''  # 22 jobs, 100% right
                    else:
                        return 'Begin Repair Delay'  # 131 jobs, 92% right
            else:
                if f['Age'] <= 8.5:
                    if f['Begin Repair Delay'] <= 1.165:
                        return 'Delay due to customer - Estimate approval '  # 127 jobs, 95% right
                    else:
                        return 'Begin Repair Delay'  # 10 jobs, 60% right
                else:
                    if f['Begin Repair Delay'] <= 0.034:
                        if f['has Appointment Date'] <= 0.5:
                            return 'Delay due to customer - Estimate approval '  # 12 jobs, 67% right
                        else:
                            return ''  # 23 jobs, 87% right
                    else:
                        return 'Delay due to customer - Estimate approval '  # 41 jobs, 83% right
        else:
            if f['Home Service'] <= 0.5:
                if f['Estimate Creation Delay'] <= 0.0:
                    if f['Begin Repair Delay'] <= 1.229:
                        if f['Out of warranty'] <= 0.5:
                            if f['Age'] <= 8.5:
                                if f['Begin Repair Delay'] <= 0.006:
                                    if f['Begin Repair Delay'] <= 0.001:
                                        return 'Product Exchange Delay'  # 23 jobs, 78% right
                                    else:
                                        return 'Repair Compeletion Delay'  # 14 jobs, 57% right
                                else:
                                    return 'Product Exchange Delay'  # 81 jobs, 88% right
                            else:
                                if f['Begin Repair Delay'] <= 0.001:
                                    if f['Allocation Delay'] <= 0.014:
                                        if f['Allocation Delay'] <= 0.001:
                                            return 'Product Exchange Delay'  # 10 jobs, 60% right
                                        else:
                                            return 'Repair Compeletion Delay'  # 12 jobs, 83% right
                                    else:
                                        return 'Product Exchange Delay'  # 10 jobs, 80% right
                                else:
                                    return 'Product Exchange Delay'  # 180 jobs, 71% right
                        else:
                            if f['Allocation Delay'] <= 0.0:
                                return 'Product Exchange Delay'  # 70 jobs, 81% right
                            else:
                                if f['Allocation Delay'] <= 0.055:
                                    if f['Age'] <= 20.0:
                                        return 'Repair Compeletion Delay'  # 91 jobs, 75% right
                                    else:
                                        return 'Product Exchange Delay'  # 14 jobs, 50% right
                                else:
                                    return 'Product Exchange Delay'  # 12 jobs, 58% right
                    else:
                        if f['Age'] <= 10.5:
                            return 'Product Exchange Delay'  # 35 jobs, 94% right
                        else:
                            if f['Begin Repair Delay'] <= 2.602:
                                return 'Product Exchange Delay'  # 17 jobs, 88% right
                            else:
                                if f['Begin Repair Delay'] <= 7.474:
                                    return 'Begin Repair Delay'  # 12 jobs, 67% right
                                else:
                                    return 'Product Exchange Delay'  # 10 jobs, 90% right
                else:
                    return 'Product Exchange Delay'  # 534 jobs, 98% right
            else:
                return 'Product Exchange Delay'  # 1529 jobs, 100% right
    else:
        if f['Part Invoice Delay'] <= 2.458:
            if f['Estimate Processing Delay'] <= 3.481:
                if f['Logistics Delay'] <= 2.451:
                    if f['Begin Repair Delay'] <= 1.504:
                        if f['Newsis to SAP Delay'] <= 0.016:
                            if f['Part Request Delay'] <= 2.491:
                                if f['Estimate Processing Delay'] <= 1.475:
                                    if f['Delay by ASC Store PIC'] <= 1.502:
                                        if f['Estimate Creation Delay'] <= 2.55:
                                            return 'Part Allocated From MSL Stock- Closer Delay '  # 376 jobs, 95% right
                                        else:
                                            return 'ASC Created Delay Estimate'  # 15 jobs, 87% right
                                    else:
                                        return 'Part Order Delay by Store PIC'  # 46 jobs, 87% right
                                else:
                                    if f['Age'] <= 6.5:
                                        if f['Logistics Delay'] <= 1.518:
                                            return 'Product Exchange Delay'  # 42 jobs, 90% right
                                        else:
                                            if f['Estimate Processing Delay'] <= 2.894:
                                                if f['Allocation Delay'] <= 0.0:
                                                    return 'Product Exchange Delay'  # 11 jobs, 64% right
                                                else:
                                                    return 'Part Supply Delay - Due to Courier'  # 10 jobs, 30% right
                                            else:
                                                return 'Product Exchange Delay'  # 14 jobs, 93% right
                                    else:
                                        if f['Part Request Delay'] <= 0.001:
                                            if f['Part Request Delay'] <= 0.0:
                                                return 'Product Exchange Delay'  # 12 jobs, 25% right
                                            else:
                                                return 'Part Supply Delay'  # 10 jobs, 40% right
                                        else:
                                            return 'Product Exchange Delay'  # 12 jobs, 75% right
                            else:
                                return 'Part Order Delay by Store PIC'  # 109 jobs, 94% right
                        else:
                            if f['Repair Delay'] <= 0.506:
                                if f['Part Invoice Delay'] <= 1.708:
                                    if f['Newsis to SAP Delay'] <= 1.492:
                                        if f['Logistics Delay'] <= 1.5:
                                            if f['Estimate Processing Delay'] <= 1.461:
                                                if f['Part Request Delay'] <= 1.447:
                                                    return 'Repair Compeletion Delay'  # 243 jobs, 79% right
                                                else:
                                                    return 'Part Order Delay by Store PIC'  # 51 jobs, 96% right
                                            else:
                                                return 'Delay due to customer - Estimate approval '  # 137 jobs, 99% right
                                        else:
                                            if f['Part Invoice Delay'] <= 0.958:
                                                if f['Estimate Processing Delay'] <= 1.25:
                                                    return 'Part Supply Delay - Due to Courier'  # 356 jobs, 50% right
                                                else:
                                                    return 'Part Order Delay & Part Supply Delay'  # 182 jobs, 92% right
                                            else:
                                                if f['Part Request Delay'] <= 0.975:
                                                    return 'Part Supply Delay - Due to Courier'  # 265 jobs, 97% right
                                                else:
                                                    return 'Part Order Delay by Store PIC'  # 17 jobs, 59% right
                                    else:
                                        if f['Estimate Processing Delay'] <= 1.879:
                                            return 'Newsis Delay'  # 186 jobs, 96% right
                                        else:
                                            return 'Delay due to customer - Estimate approval '  # 11 jobs, 45% right
                                else:
                                    if f['Logistics Delay'] <= 1.5:
                                        return 'Part Supply Delay'  # 179 jobs, 96% right
                                    else:
                                        return 'Part Supply & Courier Delay'  # 261 jobs, 95% right
                            else:
                                if f['Repair Delay'] <= 4.247:
                                    if f['Newsis to SAP Delay'] <= 2.472:
                                        if f['Part Request Delay'] <= 3.236:
                                            if f['Part Invoice Delay'] <= 0.958:
                                                return 'Part  Supply Delay & Repair Delay'  # 836 jobs, 81% right
                                            else:
                                                if f['Logistics Delay'] <= 1.499:
                                                    return 'Part  Supply Delay & Repair Delay'  # 181 jobs, 76% right
                                                else:
                                                    return 'Part Supply Delay - Due to Courier'  # 252 jobs, 42% right
                                        else:
                                            return 'Part Order Delay by Store PIC'  # 42 jobs, 93% right
                                    else:
                                        return 'Newsis Delay'  # 56 jobs, 96% right
                                else:
                                    if f['Estimate approved'] <= 0.5:
                                        if f['Total Order Delay'] <= 1.649:
                                            if f['Logistics Delay'] <= 0.796:
                                                if f['Appointment wait'] <= 0.864:
                                                    return 'Part Supply Delay'  # 24 jobs, 67% right
                                                else:
                                                    return 'Repair Compeletion Delay'  # 13 jobs, 54% right
                                            else:
                                                if f['Logistics Delay'] <= 1.638:
                                                    return 'Repair Compeletion Delay'  # 49 jobs, 51% right
                                                else:
                                                    return 'Part Supply Delay'  # 25 jobs, 44% right
                                        else:
                                            if f['Repair Delay'] <= 6.868:
                                                return 'Repair Compeletion Delay'  # 16 jobs, 81% right
                                            else:
                                                if f['Delay by ASC Store PIC'] <= 0.032:
                                                    return 'Part  Supply Delay & Repair Delay'  # 10 jobs, 70% right
                                                else:
                                                    return 'Repair Compeletion Delay'  # 18 jobs, 39% right
                                    else:
                                        if f['Appointment wait'] <= 0.18:
                                            if f['Logistics Delay'] <= 0.723:
                                                return 'Part Supply Delay'  # 48 jobs, 73% right
                                            else:
                                                if f['Part Invoice Delay'] <= 0.458:
                                                    return 'Part Supply Delay'  # 97 jobs, 53% right
                                                else:
                                                    return 'Repair Compeletion Delay'  # 25 jobs, 32% right
                                        else:
                                            if f['Part Invoice Delay'] <= 0.292:
                                                if f['Appointment wait'] <= 1.269:
                                                    return 'Repair Compeletion Delay'  # 33 jobs, 64% right
                                                else:
                                                    return 'Part Supply Delay'  # 29 jobs, 45% right
                                            else:
                                                return 'Part Order Delay by Store PIC'  # 11 jobs, 45% right
                    else:
                        if f['Part Invoice Delay'] <= -0.042:
                            return 'Part Allocated From MSL Stock- Closer Delay '  # 10 jobs, 90% right
                        else:
                            if f['Total Order Delay'] <= 3.702:
                                if f['Age'] <= 15.5:
                                    if f['Delay by ASC Store PIC'] <= 0.0:
                                        if f['Estimate Creation Delay'] <= 0.0:
                                            return 'Part Allocated From MSL Stock- Closer Delay '  # 10 jobs, 50% right
                                        else:
                                            return 'Begin Repair Delay'  # 27 jobs, 96% right
                                    else:
                                        return 'Begin Repair Delay'  # 318 jobs, 97% right
                                else:
                                    return 'Begin Repair Delay'  # 13 jobs, 46% right
                            else:
                                if f['Logistics Delay'] <= 1.512:
                                    return 'Part Order Delay by Store PIC'  # 12 jobs, 33% right
                                else:
                                    return 'Begin Repair Delay'  # 23 jobs, 70% right
                else:
                    if f['Repair Delay'] <= 2.287:
                        if f['Newsis to SAP Delay'] <= 0.038:
                            if f['Delay by ASC Store PIC'] <= 1.488:
                                if f['Part Request Delay'] <= 1.954:
                                    if f['Estimate Processing Delay'] <= 0.989:
                                        return 'Part Allocated From MSL Stock- Closer Delay '  # 116 jobs, 95% right
                                    else:
                                        return 'Product Exchange Delay'  # 10 jobs, 80% right
                                else:
                                    return 'Part Order Delay & Part Supply Delay'  # 23 jobs, 74% right
                            else:
                                return 'Part Order Delay by Store PIC'  # 28 jobs, 96% right
                        else:
                            if f['Newsis to SAP Delay'] <= 2.374:
                                if f['Part Request Delay'] <= 2.459:
                                    if f['Delay by ASC Store PIC'] <= 2.403:
                                        if f['Estimate Creation Delay'] <= 2.354:
                                            if f['Logistics Delay'] <= 2.5:
                                                if f['Estimate Processing Delay'] <= 1.188:
                                                    return 'Part Supply Delay - Due to Courier'  # 174 jobs, 73% right
                                                else:
                                                    return 'Part Order Delay & Part Supply Delay'  # 22 jobs, 77% right
                                            else:
                                                return 'Part Supply Delay - Due to Courier'  # 2551 jobs, 98% right
                                        else:
                                            return 'ASC Created Delay Estimate'  # 16 jobs, 100% right
                                    else:
                                        if f['Logistics Delay'] <= 3.518:
                                            return 'Part Order Delay by Store PIC'  # 22 jobs, 95% right
                                        else:
                                            return 'Part Order Delay & Part Supply Delay'  # 15 jobs, 100% right
                                else:
                                    return 'Part Order Delay & Part Supply Delay'  # 45 jobs, 89% right
                            else:
                                return 'Newsis Delay'  # 59 jobs, 97% right
                    else:
                        if f['Newsis to SAP Delay'] <= 0.052:
                            if f['Estimate Processing Delay'] <= 1.17:
                                if f['Part Request Delay'] <= 2.182:
                                    if f['Begin Repair Delay'] <= 2.383:
                                        return 'Part Allocated From MSL Stock- Closer Delay '  # 120 jobs, 93% right
                                    else:
                                        return 'Part Supply Delay - Due to Courier'  # 11 jobs, 64% right
                                else:
                                    return 'Part Order Delay & Part Supply Delay'  # 27 jobs, 70% right
                            else:
                                if f['Age'] <= 7.5:
                                    return 'Product Exchange Delay'  # 26 jobs, 88% right
                                else:
                                    return 'Part Order Delay & Part Supply Delay'  # 10 jobs, 60% right
                        else:
                            if f['Part Request Delay'] <= 0.063:
                                if f['Logistics Delay'] <= 2.5:
                                    if f['Repair Delay'] <= 4.132:
                                        return 'Part  Supply Delay & Repair Delay'  # 15 jobs, 87% right
                                    else:
                                        return 'Repair Compeletion Delay'  # 11 jobs, 36% right
                                else:
                                    if f['Repair Delay'] <= 2.757:
                                        return 'Part  Supply Delay & Repair Delay'  # 10 jobs, 50% right
                                    else:
                                        if f['Estimate Creation Delay'] <= 0.036:
                                            if f['Part Invoice Delay'] <= 1.292:
                                                return 'Part  Supply Delay & Repair Delay'  # 217 jobs, 91% right
                                            else:
                                                if f['Part Invoice Delay'] <= 1.958:
                                                    return 'Part Supply Delay'  # 10 jobs, 40% right
                                                else:
                                                    return 'Part  Supply Delay & Repair Delay'  # 16 jobs, 94% right
                                        else:
                                            return 'Part  Supply Delay & Repair Delay'  # 12 jobs, 58% right
                            else:
                                return 'Part Order Delay & Part Supply Delay'  # 11 jobs, 45% right
            else:
                if f['Logistics Delay'] <= 4.682:
                    return 'Delay due to customer - Estimate approval '  # 1036 jobs, 98% right
                else:
                    if f['Estimate Processing Delay'] <= 5.541:
                        return 'Part Order Delay & Part Supply Delay'  # 12 jobs, 100% right
                    else:
                        return 'Delay due to customer - Estimate approval '  # 14 jobs, 93% right
        else:
            if f['Logistics Delay'] <= 2.5:
                if f['Estimate Processing Delay'] <= 4.21:
                    if f['Repair Delay'] <= 2.619:
                        if f['Part Request Delay'] <= 2.049:
                            if f['Begin Repair Delay'] <= 2.52:
                                if f['Estimate Creation Delay'] <= 2.332:
                                    if f['Delay by ASC Store PIC'] <= 2.464:
                                        if f['Newsis to SAP Delay'] <= 0.049:
                                            return 'Part Allocated From MSL Stock- Closer Delay '  # 12 jobs, 58% right
                                        else:
                                            if f['Estimate Processing Delay'] <= 3.071:
                                                return 'Part Supply Delay'  # 2418 jobs, 97% right
                                            else:
                                                if f['Part Invoice Delay'] <= 5.125:
                                                    return 'Delay due to customer - Estimate approval '  # 13 jobs, 69% right
                                                else:
                                                    return 'Part Supply Delay'  # 19 jobs, 100% right
                                    else:
                                        return 'Part Order Delay & Part Supply Delay'  # 11 jobs, 100% right
                                else:
                                    return 'ASC Created Delay Estimate'  # 18 jobs, 100% right
                            else:
                                return 'Part Supply Delay - Due to Courier'  # 24 jobs, 96% right
                        else:
                            if f['Delay by ASC Store PIC'] <= 0.0:
                                return 'Part Order Delay by Store PIC'  # 10 jobs, 50% right
                            else:
                                return 'Part Order Delay & Part Supply Delay'  # 36 jobs, 89% right
                    else:
                        if f['Delay by ASC Store PIC'] <= 0.0:
                            if f['Part Request Delay'] <= 2.516:
                                if f['Estimate Processing Delay'] <= 3.43:
                                    return 'Part Allocated From MSL Stock- Closer Delay '  # 86 jobs, 90% right
                                else:
                                    return 'Part Supply Delay'  # 12 jobs, 92% right
                            else:
                                return 'Part Order Delay by Store PIC'  # 20 jobs, 75% right
                        else:
                            if f['Estimate Processing Delay'] <= 0.0:
                                if f['Repair Delay'] <= 6.98:
                                    return 'Part  Supply Delay & Repair Delay'  # 71 jobs, 86% right
                                else:
                                    if f['Age'] <= 24.5:
                                        if f['Allocation Delay'] <= 0.001:
                                            return 'Part Supply Delay'  # 10 jobs, 50% right
                                        else:
                                            return 'Part  Supply Delay & Repair Delay'  # 10 jobs, 50% right
                                    else:
                                        return 'Part  Supply Delay & Repair Delay'  # 14 jobs, 93% right
                            else:
                                if f['Repair Delay'] <= 5.143:
                                    if f['Delay by ASC Store PIC'] <= 0.054:
                                        if f['Newsis to SAP Delay'] <= 0.304:
                                            return 'Part Supply Delay'  # 10 jobs, 40% right
                                        else:
                                            return 'Part  Supply Delay & Repair Delay'  # 12 jobs, 58% right
                                    else:
                                        return 'Part  Supply Delay & Repair Delay'  # 19 jobs, 63% right
                                else:
                                    return 'Part Supply Delay'  # 23 jobs, 70% right
                else:
                    if f['Part Invoice Delay'] <= 11.708:
                        if f['Estimate Processing Delay'] <= 5.17:
                            if f['Part Invoice Delay'] <= 4.625:
                                return 'Delay due to customer - Estimate approval '  # 15 jobs, 100% right
                            else:
                                return 'Part Order Delay & Part Supply Delay'  # 15 jobs, 67% right
                        else:
                            return 'Delay due to customer - Estimate approval '  # 118 jobs, 93% right
                    else:
                        return 'Part Order Delay & Part Supply Delay'  # 30 jobs, 97% right
            else:
                if f['Repair Delay'] <= 2.329:
                    if f['Estimate Processing Delay'] <= 4.554:
                        if f['Part Request Delay'] <= 2.485:
                            if f['Begin Repair Delay'] <= 2.471:
                                if f['Estimate Creation Delay'] <= 1.985:
                                    if f['Newsis to SAP Delay'] <= 0.107:
                                        return 'Part Allocated From MSL Stock- Closer Delay '  # 12 jobs, 67% right
                                    else:
                                        return 'Part Supply & Courier Delay'  # 741 jobs, 95% right
                                else:
                                    return 'ASC Created Delay Estimate'  # 10 jobs, 80% right
                            else:
                                return 'Part Supply Delay - Due to Courier'  # 14 jobs, 100% right
                        else:
                            return 'Part Order Delay & Part Supply Delay'  # 21 jobs, 90% right
                    else:
                        return 'Delay due to customer - Estimate approval '  # 33 jobs, 73% right
                else:
                    if f['Newsis to SAP Delay'] <= 0.006:
                        if f['Estimate Processing Delay'] <= 1.177:
                            if f['Part Request Delay'] <= 2.609:
                                return 'Part Allocated From MSL Stock- Closer Delay '  # 23 jobs, 87% right
                            else:
                                return 'Part Order Delay & Part Supply Delay'  # 11 jobs, 73% right
                        else:
                            if f['Estimate Processing Delay'] <= 4.503:
                                if f['Age'] <= 6.5:
                                    return 'Product Exchange Delay'  # 12 jobs, 67% right
                                else:
                                    return 'Part Supply & Courier Delay'  # 15 jobs, 33% right
                            else:
                                return 'Part Order Delay & Part Supply Delay'  # 12 jobs, 58% right
                    else:
                        if f['Estimate Processing Delay'] <= 2.589:
                            return 'Part  Supply Delay & Repair Delay'  # 71 jobs, 65% right
                        else:
                            return 'Delay due to customer - Estimate approval '  # 10 jobs, 50% right
