%% Localisation automatique des fixations - tous les fichiers T disponibles
% Ce script :
% 1) Lit tous les fichiers T.mat dans T_AllConditions_Seg1
% 2) Déduit automatiquement Participant et Condition à partir du nom du fichier T
% 3) Va chercher le fichier GRAD correspondant dans __GRAD RAW\<conditionFolder>
% 4) Attribue chaque point de fixation à :
%       Visage, Seins, Genital ou FixationHorsZone
% 5) Si plusieurs zones sont valides, attribue la zone la plus proche
% 6) Regroupe les points successifs d'une même fixation
% 7) Résume le nombre et la durée des fixations par zone
% 8) Sauvegarde les T localisés + un résumé Excel final

clear;
clc;
tic;

%% === DOSSIERS ===

baseFolder = 'C:\Users\Public\Documents\1 - ETUDE LABO\____DONNEES_REGROUPEES_NEW_SEGMENTS';

tFolder = fullfile(baseFolder, '_E-T_ARTICLE 2', 'T_AllConditions_Seg2');

gradBaseFolder = fullfile(baseFolder, '__GRAD RAW');

outputFolder = fullfile(baseFolder, '_E-T_ARTICLE 2');

outputTLocFolder = fullfile(outputFolder, 'T_LocalisationFixations_AllConditions_Seg2');

if ~exist(outputTLocFolder, 'dir')
    mkdir(outputTLocFolder);
end

outputExcel = fullfile(outputFolder, 'FixLocSummary_AllConditions_Seg2.xlsx');

%% === CONDITIONS / DOSSIERS GRAD ===
% FolderName = nom du sous-dossier dans __GRAD RAW
% ConditionLabel = nom de condition dans les fichiers T

conditionTable = table( ...
    ["Neutre"; "PIEI";  "PIEP";  "PPEI";  "PPEP"], ...
    ["NEUTRE"; "PI_EI"; "PI_EP"; "PP_EI"; "PP_EP"], ...
    'VariableNames', {'FolderName', 'ConditionLabel'} ...
);

%% === PARAMÈTRES DE LOCALISATION ===
% Seuils équivalents à une distance d'environ 250 cm.
% Anciennes valeurs empiriques à 450 cm :
% Visage = 2.15 -> 3.9 à 250 cm
% Seins = 2.8 -> 5.0 à 250 cm
% Genital = 2.5 -> 4.5 à 250 cm

roiNames = ["Visage", "Seins", "Genital"];

roiColumns = ["AngleYeuxVisage", "AngleYeuxSeins", "AngleYeuxGenital"];

roiMin = [0.01, 0.01, 0.01];
roiMax = [3.9, 5, 4.5];

expectedZones = ["Visage", "Seins", "Genital", "FixationHorsZone"];

% Tolérance de matching entre T.Value_ElapsedTime et GRAD.Time
timeTolerance = 0.02; % 20 ms

%% === TROUVER TOUS LES FICHIERS T ===

tFiles = dir(fullfile(tFolder, '*_T.mat'));

if isempty(tFiles)
    error('Aucun fichier T trouvé dans : %s', tFolder);
end

fprintf('Nombre de fichiers T trouvés : %d\n', numel(tFiles));

%% === INITIALISATION ===

finalSummary = table();
errorLog = {};

%% === BOUCLE SUR TOUS LES FICHIERS T ===

for f = 1:numel(tFiles)

    tFileName = tFiles(f).name;
    tFilePath = fullfile(tFiles(f).folder, tFileName);

    try
        fprintf('\nTraitement du fichier T : %s\n', tFileName);

        %% === EXTRAIRE PARTICIPANT ET CONDITION DU NOM DU FICHIER ===
        % Format attendu :
        % ETS-PS05_PI_EI_T.mat
        % ETS-PS05_NEUTRE_T.mat

        tokens = regexp(tFileName, '(ETS-PS\d+)_(.+)_T\.mat$', 'tokens');

        if isempty(tokens)
            error('Impossible d’extraire Participant et Condition du nom : %s', tFileName);
        end

        Participant = string(tokens{1}{1});
        Condition = string(tokens{1}{2});

        %% === TROUVER LE DOSSIER GRAD CORRESPONDANT À LA CONDITION ===

        idxCond = strcmp(conditionTable.ConditionLabel, Condition);

        if ~any(idxCond)
            error('Condition non reconnue dans conditionTable : %s', Condition);
        end

        folderName = conditionTable.FolderName(idxCond);
        gradFolder = fullfile(gradBaseFolder, folderName);

        if ~exist(gradFolder, 'dir')
            error('Dossier GRAD absent : %s', gradFolder);
        end

        %% === LIRE T ===

        loadedT = load(tFilePath);

        if ~isfield(loadedT, 'T')
            error('Le fichier T ne contient pas de variable nommée T.');
        end

        T = loadedT.T;

        if isempty(T)
            error('La table T est vide.');
        end

        requiredTVars = ["Value_Fixation"];

        for rv = 1:numel(requiredTVars)
            if ~ismember(requiredTVars(rv), T.Properties.VariableNames)
                error('Variable absente dans T : %s', requiredTVars(rv));
            end
        end

        % Pour matcher avec GRAD.Time recalé à zéro, on utilise idéalement Value_ElapsedTime.
        if ismember('Value_ElapsedTime', T.Properties.VariableNames)
            timeVarT = 'Value_ElapsedTime';
        elseif ismember('Time', T.Properties.VariableNames)
            timeVarT = 'Time';
            warning('Value_ElapsedTime absent dans %s. Utilisation de Time.', tFileName);
        else
            error('Aucune colonne temporelle trouvée dans T.');
        end

        %% === LIRE LE FICHIER GRAD CORRESPONDANT ===

        gradFiles = dir(fullfile(gradFolder, sprintf('*%s*ColliderPosition_output.csv', Participant)));

        if isempty(gradFiles)
            gradFiles = dir(fullfile(gradFolder, sprintf('*%s*.csv', Participant)));
        end

        if isempty(gradFiles)
            error('Fichier GRAD introuvable dans %s pour %s - %s.', gradFolder, Participant, Condition);
        elseif numel(gradFiles) > 1
            warning('Plusieurs fichiers GRAD trouvés pour %s - %s. Le premier est utilisé : %s', ...
                Participant, Condition, gradFiles(1).name);
        end

        gradPath = fullfile(gradFiles(1).folder, gradFiles(1).name);

        GRAD = readtable(gradPath);

        if isempty(GRAD)
            error('Fichier GRAD vide.');
        end

        if ~ismember('Time', GRAD.Properties.VariableNames)
            error('Colonne Time absente dans GRAD.');
        end

        for rc = 1:numel(roiColumns)
            if ~ismember(roiColumns(rc), GRAD.Properties.VariableNames)
                error('Colonne ROI absente dans GRAD : %s', roiColumns(rc));
            end
        end

        %% === NETTOYER ET RECALER LE TEMPS GRAD ===

        if ismember('AngleYeuxDevant', GRAD.Properties.VariableNames)
            invalidRows = GRAD.AngleYeuxDevant == -1;
            GRAD(invalidRows, :) = [];
        end

        if isempty(GRAD)
            error('GRAD vide après retrait des lignes invalides.');
        end

        GRAD.Time = GRAD.Time - GRAD.Time(1);

        %% === LOCALISER CHAQUE POINT DE FIXATION ===

        T.LocalisationFixation = repmat({''}, height(T), 1);

        nNonTrouve = 0;

        for i = 1:height(T)

            if T.Value_Fixation(i) == 1

                timestamp = T.(timeVarT)(i);

                [minDiff, idxGRAD] = min(abs(GRAD.Time - timestamp));

                if isempty(idxGRAD) || minDiff > timeTolerance
                    T.LocalisationFixation{i} = 'NonTrouveDansGRAD';
                    nNonTrouve = nNonTrouve + 1;
                    continue;
                end

                angleVals = NaN(1, numel(roiNames));

                for r = 1:numel(roiNames)
                    angleVals(r) = GRAD{idxGRAD, roiColumns(r)};
                end

                isInROI = angleVals >= roiMin & angleVals <= roiMax;

                if ~any(isInROI)

                    T.LocalisationFixation{i} = 'FixationHorsZone';

                else

                    % Si plusieurs zones sont valides, choisir la plus proche,
                    % donc celle avec le plus petit angle.
                    validAngles = angleVals;
                    validAngles(~isInROI) = Inf;

                    [~, idxClosestROI] = min(validAngles);

                    T.LocalisationFixation{i} = char(roiNames(idxClosestROI));

                end
            end
        end

        %% === REGROUPER LES POINTS SUCCESSIFS EN FIXATIONS ===

        fixation_groups = {};
        in_fixation = false;
        start_idx = NaN;

        for i = 1:height(T)

            if T.Value_Fixation(i) == 1

                if ~in_fixation
                    in_fixation = true;
                    start_idx = i;
                end

            else

                if in_fixation

                    end_idx = i - 1;
                    in_fixation = false;

                    subT = T(start_idx:end_idx, :);

                    [dominant_loc, duration] = getDominantFixationLocation(subT);

                    if dominant_loc ~= ""
                        fixation_groups{end+1, 1} = char(dominant_loc);
                        fixation_groups{end, 2} = duration;
                    end
                end
            end
        end

        if in_fixation

            subT = T(start_idx:end, :);

            [dominant_loc, duration] = getDominantFixationLocation(subT);

            if dominant_loc ~= ""
                fixation_groups{end+1, 1} = char(dominant_loc);
                fixation_groups{end, 2} = duration;
            end
        end

        %% === RÉSUMÉ PAR ZONE ===

        rowStruct = struct();

        rowStruct.Participant = Participant;
        rowStruct.Condition = Condition;
        rowStruct.NPoints = height(T);
        rowStruct.NFixationPoints = sum(T.Value_Fixation == 1);
        rowStruct.NFixationPointsNonTrouves = nNonTrouve;
        rowStruct.NFixationsTotal = size(fixation_groups, 1);

        if isempty(fixation_groups)

            for z = 1:numel(expectedZones)

                zoneChar = char(expectedZones(z));

                rowStruct.([zoneChar '_NumberOfFixations']) = 0;
                rowStruct.([zoneChar '_TotalDuration']) = 0;
                rowStruct.([zoneChar '_MeanDuration']) = NaN;
                rowStruct.([zoneChar '_StdDuration']) = NaN;
            end

        else

            zones = string(fixation_groups(:, 1));
            durations = cell2mat(fixation_groups(:, 2));

            [unique_zones, ~, zone_idx] = unique(zones);

            num_fix = accumarray(zone_idx, 1);
            tot_dur = accumarray(zone_idx, durations);
            mean_dur = accumarray(zone_idx, durations, [], @mean);
            std_dur = accumarray(zone_idx, durations, [], @std);

            for z = 1:numel(expectedZones)

                zone = expectedZones(z);
                zoneChar = char(zone);

                idxZone = strcmp(unique_zones, zone);

                if any(idxZone)

                    ii = find(idxZone);

                    rowStruct.([zoneChar '_NumberOfFixations']) = num_fix(ii);
                    rowStruct.([zoneChar '_TotalDuration']) = tot_dur(ii);
                    rowStruct.([zoneChar '_MeanDuration']) = mean_dur(ii);
                    rowStruct.([zoneChar '_StdDuration']) = std_dur(ii);

                else

                    rowStruct.([zoneChar '_NumberOfFixations']) = 0;
                    rowStruct.([zoneChar '_TotalDuration']) = 0;
                    rowStruct.([zoneChar '_MeanDuration']) = NaN;
                    rowStruct.([zoneChar '_StdDuration']) = NaN;

                end
            end
        end

        %% === SAUVEGARDER LE T LOCALISÉ ===

        TlocFile = fullfile(outputTLocFolder, sprintf('%s_%s_T_LocalisationFixations.mat', Participant, Condition));

        if exist(TlocFile, 'file')
            delete(TlocFile);
        end

        save(TlocFile, 'T');

        %% === AJOUTER AU TABLEAU FINAL ===

        rowTable = struct2table(rowStruct);

        if isempty(finalSummary)
            finalSummary = rowTable;
        else
            finalSummary = [finalSummary; rowTable];
        end

    catch ME

        warning('Erreur fichier %s : %s', tFileName, ME.message);

        errorLog(end+1, :) = {string(tFileName), string(ME.message)};

        continue;

    end
end

%% === EXPORT FINAL ===

if ~isempty(finalSummary)
    finalSummary = sortrows(finalSummary, {'Participant', 'Condition'});
    writetable(finalSummary, outputExcel, 'Sheet', 'Resume');
else
    warning('finalSummary est vide. Aucun résumé à écrire.');
end

if ~isempty(errorLog)
    errorTable = cell2table(errorLog, ...
        'VariableNames', {'FichierT', 'Erreur'});
    writetable(errorTable, outputExcel, 'Sheet', 'Erreurs');
end

fprintf('\nFichier résumé exporté : %s\n', outputExcel);
fprintf('\nDossier T localisés : %s\n', outputTLocFolder);

toc;


%% ============================================================
%% FONCTION LOCALE : LOCALISATION DOMINANTE D'UNE FIXATION
%% ============================================================

function [dominant_loc, duration] = getDominantFixationLocation(subT)

    if ismember('Value_ElapsedTime', subT.Properties.VariableNames)
        duration = subT.Value_ElapsedTime(end) - subT.Value_ElapsedTime(1);
    else
        duration = subT.Time(end) - subT.Time(1);
    end

    loc = string(subT.LocalisationFixation);

    % Retirer labels vides ou techniques
    invalidLabels = ["", "NonTrouveDansGRAD"];

    keep = ~ismember(loc, invalidLabels);

    loc = loc(keep);

    if isempty(loc)
        dominant_loc = "";
        return;
    end

    % Garder seulement les zones analytiques
    validZones = ["Visage", "Seins", "Genital", "FixationHorsZone"];

    loc = loc(ismember(loc, validZones));

    if isempty(loc)
        dominant_loc = "";
        return;
    end

    dominant_loc = string(mode(categorical(loc)));

end