import { INewJoiner } from '../models/INewJoiner';

export interface INewJoinerService {
  getNewJoiners(daysBack: number, daysAhead: number): Promise<INewJoiner[]>;
}

