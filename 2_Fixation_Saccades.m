%% Extraction automatique saccades / fixations pour tous les participants et toutes les conditions
% Ce script :
% 1) Parcourt tous les participants dans la liste
% 2) Va chercher automatiquement tous les fichiers LogKEV disponibles
% 3) Déduit la condition à partir du nom du fichier
% 4) Trouve automatiquement les fichiers ColliderPosition et LogXYZ associés
% 5) Calcule les vitesses, saccades et fixations
% 6) Extrait le segment défini pour chaque condition
% 7) Sauvegarde la matrice T par Participant x Condition
% 8) Sauvegarde les coordonnées de fixation
% 9) Exporte un résumé Excel vertical : 1 ligne = 1 Participant x Condition

clear;
clc;
tic;

%% === LISTE DES PARTICIPANTS ===

participants = {
    'ETS-PS05', 'ETS-PS06','ETS-PS07','ETS-PS08','ETS-PS09','ETS-PS10','ETS-PS11','ETS-PS12','ETS-PS13','ETS-PS14', ...
    'ETS-PS15','ETS-PS16','ETS-PS17','ETS-PS18','ETS-PS19','ETS-PS20','ETS-PS21','ETS-PS22','ETS-PS23','ETS-PS24', ...
    'ETS-PS25','ETS-PS26','ETS-PS27','ETS-PS28','ETS-PS29','ETS-PS30','ETS-PS31','ETS-PS32','ETS-PS33','ETS-PS34', ...
    'ETS-PS35','ETS-PS36','ETS-PS37','ETS-PS38','ETS-PS39','ETS-PS40','ETS-PS41','ETS-PS42','ETS-PS43','ETS-PS44', ...
    'ETS-PS45','ETS-PS46','ETS-PS47','ETS-PS48','ETS-PS49','ETS-PS50','ETS-PS51','ETS-PS52','ETS-PS53','ETS-PS54', ...
    'ETS-PS55','ETS-PS56','ETS-PS57','ETS-PS58','ETS-PS59','ETS-PS60','ETS-PS61','ETS-PS62','ETS-PS63','ETS-PS64', ...
    'ETS-PS65','ETS-PS66','ETS-PS67','ETS-PS68','ETS-PS69','ETS-PS70','ETS-PS72'};

%% === DOSSIERS ===

baseParticipantFolder = 'C:\Users\Public\Documents\1 - ETUDE LABO';

outputFolder = 'C:\Users\Public\Documents\1 - ETUDE LABO\____DONNEES_REGROUPEES_NEW_SEGMENTS\E-T';

outputTFolder = fullfile(outputFolder, 'T_AllConditions');
outputFixCoordFolder = fullfile(outputFolder, 'fixationCoordinates_AllConditions');

if ~exist(outputTFolder, 'dir')
    mkdir(outputTFolder);
end

if ~exist(outputFixCoordFolder, 'dir')
    mkdir(outputFixCoordFolder);
end

outputExcel = fullfile(outputFolder, 'SaccadeFixSummary_AllConditions_Seg2.xlsx');

%% === PARAMÈTRES DE DÉTECTION ===

saccadeMaximumDurationThreshold = 0.08;   % secondes
saccadeMinimumDurationThreshold = 0.03;   % secondes
medianMultiple = 7;
amplitudeSaccadeMinimum = 1;              % degrés
SeuilFixation = 0.250;                    % secondes
fixationDispersionThreshold = 1;          % degrés

%% === SEGMENTS À EXTRAIRE ===
% Même fenêtre temporelle pour tous les participants (homme et femme uniformise).
% Ajuste les valeurs ici si nécessaire.

segmentTable = table( ...
    ["VIDE";   "NEUTRE"; "PI_EI"; "PI_EP"; "PP_EI"; "PP_EP"], ...
    [30;       107.5;       107.5;      107.5;      107.5;      107.5], ...
    [60;       130;      133.5;     133.5;     133.5;     133.5], ...
    'VariableNames', {'Condition', 'Debut', 'Fin'} ...
);

%% === INITIALISATION ===

finalSummary = table();
errorLog = {};

%% === BOUCLE PARTICIPANTS ===

for p = 1:length(participants)

    Participant = participants{p};

    try
        fprintf('\n==============================\n');
        fprintf('Participant : %s\n', Participant);
        fprintf('==============================\n');

        %% === DOSSIER PARTICIPANT ===

        FolderDataParticipant = fullfile(baseParticipantFolder, ['__' Participant], '4- E-T', '3D');

        if ~exist(FolderDataParticipant, 'dir')
            error('Dossier participant introuvable : %s', FolderDataParticipant);
        end

        %% === TROUVER TOUS LES FICHIERS LogKEV DU PARTICIPANT ===

        logKEVFiles = dir(fullfile(FolderDataParticipant, '*LogKEV*.txt'));

        if isempty(logKEVFiles)
            error('Aucun fichier LogKEV trouvé.');
        end

        %% === BOUCLE SUR LES CONDITIONS DISPONIBLES ===

        for x = 1:numel(logKEVFiles)

            try
                logKEVName = logKEVFiles(x).name;
                logKEVPath = fullfile(logKEVFiles(x).folder, logKEVName);

                %% === DÉDUIRE LA CONDITION ===

                Condition = detectConditionFromFilename(logKEVName);

                if strcmp(Condition, 'INCONNUE')
                    error('Condition inconnue pour le fichier : %s', logKEVName);
                end

                fprintf('  Condition : %s | Fichier : %s\n', Condition, logKEVName);

                %% === TROUVER LES FICHIERS ASSOCIÉS ===

                colliderPath = findAssociatedFile(FolderDataParticipant, logKEVName, 'ColliderPosition');
                logXYZPath   = findAssociatedFile(FolderDataParticipant, logKEVName, 'LogXYZ');

                if colliderPath == ""
                    error('Fichier ColliderPosition associé introuvable.');
                end

                if logXYZPath == ""
                    error('Fichier LogXYZ associé introuvable.');
                end

                %% === LECTURE DES DONNÉES ===

                TTot = readtable(logKEVPath);
                ColliderPositionTOT = readtable(colliderPath);
                Eyes_Localisation = readtable(logXYZPath); %#ok<NASGU>

                if isempty(TTot)
                    error('Table LogKEV vide.');
                end

                if ~ismember('Time', TTot.Properties.VariableNames)
                    error('Colonne Time absente dans LogKEV.');
                end

                TTot.Value_ElapsedTime = TTot.Time - TTot.Time(1);

                %% === INITIALISER LES COLONNES NÉCESSAIRES ===

                newVars = {'Value_LostFocus','Value_LostRightPupil','Value_LostLeftPupil', ...
                    'Value_LeftEyeDirectionDegrees_x','Value_LeftEyeDirectionDegrees_y', ...
                    'Value_RightEyeDirectionDegrees_x','Value_RightEyeDirectionDegrees_y', ...
                    'Value_CombinedEyesDirectionDegrees_x','Value_CombinedEyesDirectionDegrees_y', ...
                    'Value_CombinedEyesVelocityDegrees_x','Value_CombinedEyesVelocityDegrees_y','Value_CombinedEyesVelocityDegrees', ...
                    'Value_LeftEyeVelocityDegrees_x','Value_LeftEyeVelocityDegrees_y','Value_LeftEyeVelocityDegrees', ...
                    'Value_RightEyeVelocityDegrees_x','Value_RightEyeVelocityDegrees_y','Value_RightEyeVelocityDegrees', ...
                    'Value_Saccade','Value_Saccade_initialVelocity','Value_Saccade_peakVelocity', ...
                    'Value_Saccade_amplitude','Value_Saccade_duration','Value_Saccade_initial_time','Value_Saccade_final_time', ...
                    'Value_Fixation'};

                for v = 1:numel(newVars)
                    if ~ismember(newVars{v}, TTot.Properties.VariableNames)
                        TTot.(newVars{v}) = zeros(height(TTot), 1);
                    end
                end

                %% === CHOISIR LE SEGMENT SELON CONDITION ===

                [Debut, Fin] = getSegmentTimes(Condition, segmentTable);

                %% === POURCENTAGE D'OUVERTURE DES YEUX SUR LE SEGMENT BRUT ===

                idxSegmentInitial = TTot.Value_ElapsedTime >= Debut & TTot.Value_ElapsedTime <= Fin;
                T_initialSegment = TTot(idxSegmentInitial, :);

                if isempty(T_initialSegment)
                    error('Segment initial vide avant nettoyage : %.3f à %.3f', Debut, Fin);
                end

                if ismember('Value_LeftEyeOpenness', T_initialSegment.Properties.VariableNames)
                    nbTotal = height(T_initialSegment);

                    nbDifferent = sum(T_initialSegment.Value_LeftEyeOpenness ~= 1);
                    pctDifferentOpenness = (nbDifferent / nbTotal) * 100;

                    nbBelowThreshold = sum(T_initialSegment.Value_LeftEyeOpenness < 0.75);
                    pctBelowThresholdOpenness = (nbBelowThreshold / nbTotal) * 100;
                else
                    pctDifferentOpenness = NaN;
                    pctBelowThresholdOpenness = NaN;
                    warning("Variable 'Value_LeftEyeOpenness' absente pour %s - %s", Participant, Condition);
                end

                %% === DÉTECTION DES DONNÉES PERDUES ===

                requiredLostVars = {'Value_CombinedEyesGazeDirectionNormalized_x', ...
                    'Value_RightEyePupilDiameter', ...
                    'Value_LeftEyePupilDiameter'};

                for rv = 1:numel(requiredLostVars)
                    if ~ismember(requiredLostVars{rv}, TTot.Properties.VariableNames)
                        error('Variable absente dans LogKEV : %s', requiredLostVars{rv});
                    end
                end

                TTot.Value_LostFocus = (TTot.Value_CombinedEyesGazeDirectionNormalized_x == -1);
                TTot.Value_LostRightPupil = (TTot.Value_RightEyePupilDiameter == -1);
                TTot.Value_LostLeftPupil = (TTot.Value_LeftEyePupilDiameter == -1);

                rowsInvalid = TTot.Value_LostFocus == 1 | ...
                              TTot.Value_LostRightPupil == 1 | ...
                              TTot.Value_LostLeftPupil == 1;

                %% === ALIGNER ET NETTOYER ColliderPosition SI POSSIBLE ===

                if height(ColliderPositionTOT) == height(TTot)
                    ColliderPositionTOT.Value_LostFocus = TTot.Value_LostFocus;
                    ColliderPositionTOT.Value_LostRightPupil = TTot.Value_LostRightPupil;
                    ColliderPositionTOT.Value_LostLeftPupil = TTot.Value_LostLeftPupil;

                    ColliderPositionTOT(rowsInvalid, :) = [];

                    if width(ColliderPositionTOT) > 0
                        ColliderPositionTOT(:,1) = [];
                    end
                else
                    warning('ColliderPosition pas de même longueur que TTot pour %s - %s. Nettoyage non appliqué.', ...
                        Participant, Condition);
                end

                TTot(rowsInvalid, :) = [];

                if isempty(TTot)
                    error('TTot vide après retrait des lignes invalides.');
                end

                %% === CALCUL DES DIRECTIONS DU REGARD ===

                requiredGazeVars = {'Value_LeftEyeGazeDirectionNormalized_x', 'Value_LeftEyeGazeDirectionNormalized_y', 'Value_LeftEyeGazeDirectionNormalized_z', ...
                    'Value_RightEyeGazeDirectionNormalized_x', 'Value_RightEyeGazeDirectionNormalized_y', 'Value_RightEyeGazeDirectionNormalized_z', ...
                    'Value_CombinedEyesGazeDirectionNormalized_x', 'Value_CombinedEyesGazeDirectionNormalized_y', 'Value_CombinedEyesGazeDirectionNormalized_z'};

                for rv = 1:numel(requiredGazeVars)
                    if ~ismember(requiredGazeVars{rv}, TTot.Properties.VariableNames)
                        error('Variable gaze absente : %s', requiredGazeVars{rv});
                    end
                end

                TTot.Value_LeftEyeDirectionDegrees_x = atan(TTot.Value_LeftEyeGazeDirectionNormalized_x ./ TTot.Value_LeftEyeGazeDirectionNormalized_z) * 180 / pi;
                TTot.Value_LeftEyeDirectionDegrees_y = atan(TTot.Value_LeftEyeGazeDirectionNormalized_y ./ TTot.Value_LeftEyeGazeDirectionNormalized_z) * 180 / pi;

                TTot.Value_RightEyeDirectionDegrees_x = atan(TTot.Value_RightEyeGazeDirectionNormalized_x ./ TTot.Value_RightEyeGazeDirectionNormalized_z) * 180 / pi;
                TTot.Value_RightEyeDirectionDegrees_y = atan(TTot.Value_RightEyeGazeDirectionNormalized_y ./ TTot.Value_RightEyeGazeDirectionNormalized_z) * 180 / pi;

                TTot.Value_CombinedEyesDirectionDegrees_x = atan(TTot.Value_CombinedEyesGazeDirectionNormalized_x ./ TTot.Value_CombinedEyesGazeDirectionNormalized_z) * 180 / pi;
                TTot.Value_CombinedEyesDirectionDegrees_y = atan(TTot.Value_CombinedEyesGazeDirectionNormalized_y ./ TTot.Value_CombinedEyesGazeDirectionNormalized_z) * 180 / pi;

                %% === LISSAGE LÉGER DES DIRECTIONS ===

                dataToFilter = ["Value_LeftEyeDirectionDegrees_x", "Value_LeftEyeDirectionDegrees_y", ...
                                "Value_RightEyeDirectionDegrees_x", "Value_RightEyeDirectionDegrees_y", ...
                                "Value_CombinedEyesDirectionDegrees_x", "Value_CombinedEyesDirectionDegrees_y"];

                for i = 1:length(dataToFilter)
                    TTot.(dataToFilter(i)) = movmean(TTot.(dataToFilter(i)), 3);
                end

                %% === CALCUL DES VITESSES ===

                TTot = calculateVelocities(TTot, TTot.Value_CombinedEyesDirectionDegrees_x, TTot.Value_ElapsedTime, "Value_CombinedEyesVelocityDegrees_x");
                TTot = calculateVelocities(TTot, TTot.Value_CombinedEyesDirectionDegrees_y, TTot.Value_ElapsedTime, "Value_CombinedEyesVelocityDegrees_y");

                TTot = calculateVelocities(TTot, TTot.Value_LeftEyeDirectionDegrees_x, TTot.Value_ElapsedTime, "Value_LeftEyeVelocityDegrees_x");
                TTot = calculateVelocities(TTot, TTot.Value_LeftEyeDirectionDegrees_y, TTot.Value_ElapsedTime, "Value_LeftEyeVelocityDegrees_y");

                TTot = calculateVelocities(TTot, TTot.Value_RightEyeDirectionDegrees_x, TTot.Value_ElapsedTime, "Value_RightEyeVelocityDegrees_x");
                TTot = calculateVelocities(TTot, TTot.Value_RightEyeDirectionDegrees_y, TTot.Value_ElapsedTime, "Value_RightEyeVelocityDegrees_y");

                TTot = calculateVelocities_united(TTot, TTot.Value_CombinedEyesVelocityDegrees_x, TTot.Value_CombinedEyesVelocityDegrees_y, "Value_CombinedEyesVelocityDegrees");
                TTot = calculateVelocities_united(TTot, TTot.Value_LeftEyeVelocityDegrees_x, TTot.Value_LeftEyeVelocityDegrees_y, "Value_LeftEyeVelocityDegrees");
                TTot = calculateVelocities_united(TTot, TTot.Value_RightEyeVelocityDegrees_x, TTot.Value_RightEyeVelocityDegrees_y, "Value_RightEyeVelocityDegrees");

                %% === CALCUL DES SACCADES ===

                columnData = abs(TTot.Value_CombinedEyesVelocityDegrees);
                columnDataWithoutNaN = columnData(~isnan(columnData));

                if isempty(columnDataWithoutNaN)
                    error('Impossible de calculer le seuil de saccade : vitesses vides.');
                end

                combinedEyesSaccade_median = medianMultiple * median(columnDataWithoutNaN);

                TTot = saccadeCoordinateCalculation(TTot, amplitudeSaccadeMinimum, combinedEyesSaccade_median, ...
                    saccadeMaximumDurationThreshold, saccadeMinimumDurationThreshold, SeuilFixation, ...
                    "Value_CombinedEyesVelocityDegrees", "Value_CombinedEyesDirectionDegrees_x", "Value_CombinedEyesDirectionDegrees_y", ...
                    "Value_Saccade", "Value_Saccade_initialVelocity", "Value_Saccade_peakVelocity", ...
                    "Value_Saccade_amplitude", "Value_Saccade_duration");

                %% === CRITÈRES DE NETTOYAGE DES SACCADES ===

                for i = 1:height(TTot)
                    if TTot.Value_Saccade_amplitude(i) < amplitudeSaccadeMinimum
                        TTot.Value_Saccade(i) = 0;
                        TTot.Value_Saccade_initialVelocity(i) = 0;
                        TTot.Value_Saccade_peakVelocity(i) = 0;
                        TTot.Value_Saccade_amplitude(i) = 0;
                        TTot.Value_Saccade_duration(i) = 0;
                        TTot.Value_Saccade_initial_time(i) = 0;
                        TTot.Value_Saccade_final_time(i) = 0;
                    end
                end

                for i = 2:height(TTot)
                    if TTot.Value_Saccade(i) > 1 && TTot.Value_CombinedEyesVelocityDegrees(i-1) > combinedEyesSaccade_median
                        TTot.Value_Saccade(i) = 0;
                        TTot.Value_Saccade_initialVelocity(i) = 0;
                        TTot.Value_Saccade_peakVelocity(i) = 0;
                        TTot.Value_Saccade_amplitude(i) = 0;
                        TTot.Value_Saccade_duration(i) = 0;
                        TTot.Value_Saccade_initial_time(i) = 0;
                        TTot.Value_Saccade_final_time(i) = 0;
                    end
                end

                for i = 1:height(TTot)-1
                    if TTot.Value_Saccade(i) > 1 && TTot.Value_ElapsedTime(i+1) < TTot.Value_Saccade_final_time(i)
                        TTot.Value_Saccade(i+1) = 1.1;
                        TTot.Value_Saccade_final_time(i+1) = TTot.Value_Saccade_final_time(i);
                    end
                end

                %% === CALCUL DES FIXATIONS ===

                TTot = detectFixations(TTot, fixationDispersionThreshold, SeuilFixation);

                %% === EXTRAIRE LE SEGMENT FINAL ===

                idxSegment = TTot.Value_ElapsedTime >= Debut & TTot.Value_ElapsedTime <= Fin;
                T = TTot(idxSegment, :);

                if isempty(T)
                    error('Segment final vide après nettoyage : %.3f à %.3f', Debut, Fin);
                end

                %% === SAUVEGARDER T ===

                T_filename = fullfile(outputTFolder, sprintf('%s_%s_T.mat', Participant, Condition));

                if exist(T_filename, 'file')
                    delete(T_filename);
                end

                save(T_filename, 'T');

                %% === STATISTIQUES SACCADES SUR LE SEGMENT ===

                SaccadeNombre = 0;

                for i = 1:(height(T) - 1)
                    if T.Value_Saccade(i) >= 1 && T.Value_Saccade(i+1) == 0
                        SaccadeNombre = SaccadeNombre + 1;
                    end
                end

                saccadeDur = T.Value_Saccade_duration(T.Value_Saccade_duration ~= 0);
                saccadeAmp = T.Value_Saccade_amplitude(T.Value_Saccade_amplitude ~= 0);

                SaccadeDureeMoy = mean(saccadeDur, 'omitnan');
                SaccadeDureeSE = std(saccadeDur, 'omitnan');

                SaccaddeAmplitudeMoy = mean(saccadeAmp, 'omitnan');
                SaccaddeAmplitudeSE = std(saccadeAmp, 'omitnan');

                %% === STATISTIQUES FIXATIONS SUR LE SEGMENT ===

                [FixationNombre, DureeFixation, fixationCoordinates] = summarizeFixations(T);

                FixationDureeMoy = mean(DureeFixation, 'omitnan');
                FixationDurreSE = std(DureeFixation, 'omitnan');

                %% === SAUVEGARDER COORDONNÉES DE FIXATION ===

                fixCoordFilename = fullfile(outputFixCoordFolder, sprintf('fixationCoordinates_%s_%s.mat', Participant, Condition));

                if exist(fixCoordFilename, 'file')
                    delete(fixCoordFilename);
                end

                save(fixCoordFilename, "fixationCoordinates");

                %% === AJOUTER AU RÉSUMÉ FINAL ===

                resultRow = table( ...
                    string(Participant), string(Condition), ...
                    Debut, Fin, height(T), ...
                    FixationNombre, FixationDureeMoy, FixationDurreSE, ...
                    SaccadeNombre, SaccadeDureeMoy, SaccadeDureeSE, ...
                    SaccaddeAmplitudeMoy, SaccaddeAmplitudeSE, ...
                    pctDifferentOpenness, pctBelowThresholdOpenness, ...
                    'VariableNames', {'Participant','Condition', ...
                    'Debut','Fin','NPointsSegment', ...
                    'FixNombre','FixDureeMoy','FixDureeSE', ...
                    'SacNombre','SacDureeMoy','SacDureeSE','SacAmplMoy','SacAmplSE', ...
                    'PctOpennessNot1','PctOpennessBelow075'} ...
                );

                finalSummary = [finalSummary; resultRow];

            catch ME_cond

                warning('Erreur %s - %s : %s', Participant, logKEVFiles(x).name, ME_cond.message);

                errorLog(end+1,:) = {string(Participant), string(logKEVFiles(x).name), string(ME_cond.message)};

                continue;

            end
        end

    catch ME_participant

        warning('Erreur participant %s : %s', Participant, ME_participant.message);

        errorLog(end+1,:) = {string(Participant), "ALL", string(ME_participant.message)};

        continue;

    end
end

%% === EXPORT FINAL ===

if ~isempty(finalSummary)
    finalSummary = sortrows(finalSummary, {'Participant', 'Condition'});
    writetable(finalSummary, outputExcel, 'Sheet', 'Resume');
else
    warning('Aucune donnée dans finalSummary.');
end

if ~isempty(errorLog)
    errorTable = cell2table(errorLog, 'VariableNames', {'Participant','Fichier','Erreur'});
    writetable(errorTable, outputExcel, 'Sheet', 'Erreurs');
end

fprintf('\nFichier résumé exporté : %s\n', outputExcel);
fprintf('\nDossier T exporté : %s\n', outputTFolder);
fprintf('\nDossier fixationCoordinates exporté : %s\n', outputFixCoordFolder);

toc;


%% ============================================================
%% FONCTIONS LOCALES
%% ============================================================

function Condition = detectConditionFromFilename(fileName)

    if contains(fileName, '_VIDE', 'IgnoreCase', true) || contains(fileName, '_Vide', 'IgnoreCase', true)
        Condition = 'VIDE';

    elseif contains(fileName, '_NEUTRE', 'IgnoreCase', true) || contains(fileName, '_Neutre', 'IgnoreCase', true)
        Condition = 'NEUTRE';

    elseif contains(fileName, 'CHAMBRE_PV-I_', 'IgnoreCase', true)
        Condition = 'PI_EI';

    elseif contains(fileName, 'CHAMBRE_PV-P_', 'IgnoreCase', true)
        Condition = 'PP_EI';

    elseif contains(fileName, '_PV-I', 'IgnoreCase', true) && ~contains(fileName, 'CHAMBRE_PV-I', 'IgnoreCase', true)
        Condition = 'PI_EP';

    elseif contains(fileName, '_PV-P', 'IgnoreCase', true) && ~contains(fileName, 'CHAMBRE_PV-P', 'IgnoreCase', true)
        Condition = 'PP_EP';

    else
        Condition = 'INCONNUE';
    end

end


function associatedPath = findAssociatedFile(folderPath, logKEVName, targetToken)

    associatedPath = "";

    % On utilise le début du nom avant LogKEV comme préfixe commun.
    prefix = regexprep(logKEVName, 'LogKEV.*$', '');

    candidateFiles = dir(fullfile(folderPath, ['*' targetToken '*.txt']));

    if isempty(candidateFiles)
        return;
    end

    candidateNames = string({candidateFiles.name});

    idx = startsWith(candidateNames, string(prefix)) & contains(candidateNames, targetToken);

    if ~any(idx)
        % Fallback : chercher par condition approximative.
        condition = detectConditionFromFilename(logKEVName);
        idx = false(size(candidateNames));

        for k = 1:numel(candidateNames)
            if strcmp(detectConditionFromFilename(candidateNames(k)), condition)
                idx(k) = contains(candidateNames(k), targetToken);
            end
        end
    end

    foundIdx = find(idx);

    if isempty(foundIdx)
        return;
    end

    associatedPath = fullfile(folderPath, candidateFiles(foundIdx(1)).name);

end


function [Debut, Fin] = getSegmentTimes(Condition, segmentTable)

    idx = strcmp(segmentTable.Condition, Condition);

    if ~any(idx)
        error('Aucun segment défini pour la condition : %s', Condition);
    end

    Debut = segmentTable.Debut(idx);
    Fin   = segmentTable.Fin(idx);

end


function newTableWithVelocities = calculateVelocities(T, DirectionDegrees, ElapsedTime, VelocityDegrees)

    VelocityTime = max(diff(ElapsedTime), 0.001);
    Velocities = diff(DirectionDegrees) ./ VelocityTime;

    T{:, VelocityDegrees}(2:end) = Velocities;

    newTableWithVelocities = T;

end


function newTableWithVelocities_united = calculateVelocities_united(T, EyeVelocityDegrees_x, EyeVelocityDegrees_y, EyeVelocityDegrees)

    Velocity = sqrt(EyeVelocityDegrees_x.^2 + EyeVelocityDegrees_y.^2);

    T{:, EyeVelocityDegrees} = Velocity;

    newTableWithVelocities_united = T;

end


function newTableWithSaccades = saccadeCoordinateCalculation(T, amplitudeSaccadeMinimum, velocityThreshold, saccadeMaximumDurationThreshold, saccadeMinimumDurationThreshold, SeuilFixation, Value_EyeVelocityDegrees, Value_EyeDirectionDegrees_x, Value_EyeDirectionDegrees_y, Value_Saccade, ...
    Value_Saccade_initialVelocity, Value_Saccade_peakVelocity, Value_Saccade_amplitude, Value_Saccade_duration)

    skipIndex = 1;

    for i = 2:(height(T) - 1)

        if i < skipIndex
            continue;
        end

        if abs(T{i, Value_EyeVelocityDegrees}) >= velocityThreshold

            peakAmplitude = 0;

            initialTime = T{i, "Value_ElapsedTime"};
            initialPosition = [T{i-1, Value_EyeDirectionDegrees_x}, T{i-1, Value_EyeDirectionDegrees_y}];
            initialVelocity = abs(T{i, Value_EyeVelocityDegrees});
            peakVelocity = initialVelocity;

            for k = i+1:(height(T) - 1)

                currentPosition = [T{k, Value_EyeDirectionDegrees_x}, T{k, Value_EyeDirectionDegrees_y}];
                currentVelocity = abs(T{k, Value_EyeVelocityDegrees});

                peakVelocity = max(currentVelocity, peakVelocity);
                peakAmplitude = max(norm(initialPosition - currentPosition), peakAmplitude);

                duration = T{k, "Value_ElapsedTime"} - initialTime;

                inRange = (duration < saccadeMaximumDurationThreshold) && ...
                          (duration > saccadeMinimumDurationThreshold);

                if inRange && currentVelocity < velocityThreshold

                    T{i, Value_Saccade} = 1.1;
                    T{i, Value_Saccade_initialVelocity} = initialVelocity;
                    T{i, Value_Saccade_peakVelocity} = peakVelocity;
                    T{i, Value_Saccade_amplitude} = peakAmplitude;
                    T{i, Value_Saccade_duration} = duration;
                    T{i, "Value_Saccade_initial_time"} = initialTime;
                    T{i, "Value_Saccade_final_time"} = T{k, "Value_ElapsedTime"};

                    skipIndex = k;
                    break;

                elseif duration >= saccadeMaximumDurationThreshold || ...
                       (~inRange && currentVelocity < velocityThreshold)

                    skipIndex = k;
                    break;
                end
            end
        end
    end

    newTableWithSaccades = T;

end


function TTot = detectFixations(TTot, fixationDispersionThreshold, SeuilFixation)

    j = 1;

    DispersionX = [];
    DispersionY = [];
    TempsFix = [];

    for i = 2:height(TTot)

        DispersionX(j) = TTot.Value_CombinedEyesDirectionDegrees_x(i);
        DispersionY(j) = TTot.Value_CombinedEyesDirectionDegrees_y(i);
        TempsFix(j) = TTot.Value_ElapsedTime(i);

        globalDispX = max(DispersionX) - min(DispersionX);
        globalDispY = max(DispersionY) - min(DispersionY);
        fixationDuration = TempsFix(end) - TempsFix(1);

        FixationStatut = globalDispX <= fixationDispersionThreshold && ...
                         globalDispY <= fixationDispersionThreshold && ...
                         TTot.Value_Saccade(i) == 0;

        if fixationDuration >= SeuilFixation && ~FixationStatut

            TTot.Value_Fixation(i-j+1:i) = 1;

            DispersionX = [];
            DispersionY = [];
            TempsFix = [];
            j = 0;

        elseif ~FixationStatut

            DispersionX = [];
            DispersionY = [];
            TempsFix = [];
            j = 0;
        end

        j = j + 1;
    end

end


function [FixationNombre, DureeFixation, fixationCoordinates] = summarizeFixations(T)

    FixationNombre = 0;
    DureeFixation = [];
    fixationCoordinates = [];

    debutFixationCoordinates = [];
    finFixationCoordinates = [];

    j = 1;

    for i = 1:height(T)

        if i == 1 && T.Value_Fixation(i) == 1

            DebutFixation = T.Value_ElapsedTime(i);
            debutFixationCoordinates = [ ...
                T.Value_CombinedEyesGazeDirectionNormalized_x(i), ...
                T.Value_CombinedEyesGazeDirectionNormalized_y(i)];

        elseif i > 1 && T.Value_Fixation(i-1) == 0 && T.Value_Fixation(i) == 1

            DebutFixation = T.Value_ElapsedTime(i);
            debutFixationCoordinates = [ ...
                T.Value_CombinedEyesGazeDirectionNormalized_x(i), ...
                T.Value_CombinedEyesGazeDirectionNormalized_y(i)];
        end

        if i < height(T) && T.Value_Fixation(i) == 1 && T.Value_Fixation(i+1) == 0

            FinFixation = T.Value_ElapsedTime(i);
            finFixationCoordinates = [ ...
                T.Value_CombinedEyesGazeDirectionNormalized_x(i), ...
                T.Value_CombinedEyesGazeDirectionNormalized_y(i)];

            FixationNombre = FixationNombre + 1;
            DureeFixation(j) = FinFixation - DebutFixation;

            fixationCoordinates(FixationNombre, :) = mean([debutFixationCoordinates; finFixationCoordinates]);

            j = j + 1;

        elseif i == height(T) && T.Value_Fixation(i) == 1

            FinFixation = T.Value_ElapsedTime(i);
            finFixationCoordinates = [ ...
                T.Value_CombinedEyesGazeDirectionNormalized_x(i), ...
                T.Value_CombinedEyesGazeDirectionNormalized_y(i)];

            FixationNombre = FixationNombre + 1;
            DureeFixation(j) = FinFixation - DebutFixation;

            fixationCoordinates(FixationNombre, :) = mean([debutFixationCoordinates; finFixationCoordinates]);

            j = j + 1;
        end
    end

end