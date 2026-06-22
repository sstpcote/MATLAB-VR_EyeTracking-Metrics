%% Extraction automatique des métriques GRAD
% Ce script :
% 1) Parcourt tous les sous-dossiers de conditions dans GRAD RAW
% 2) Traite tous les fichiers GRAD de chaque condition
% 3) Déduit le participant à partir du nom de fichier
% 4) Déduit la condition à partir du nom du dossier
% 5) Nettoie les lignes invalides AngleYeuxDevant == -1
% 6) Recale le temps à partir du début du fichier
% 7) Extrait le segment temporel défini pour chaque condition
% 8) Calcule mean, SD, CV et D2 pour chaque ROI
% 9) Exporte un fichier Excel avec Résumé + Erreurs

clear;
clc;
tic;

%% === PARAMÈTRES À MODIFIER ===

baseFolder = 'C:\Users\Public\Documents\1 - ETUDE LABO\____DONNEES_REGROUPEES_NEW_SEGMENTS\GRAD RAW';

outputPath = fullfile(baseFolder, 'GRADSummary_AllConditions_Seg2.xlsx');

%% === CONDITIONS À TRAITER ET SEGMENTS TEMPORELS ===
% Ajuste les temps ici si nécessaire.

conditionsInfo = table( ...
    ["Neutre"; "PIEI"; "PIEP"; "PPEI"; "PPEP"], ...
    ["NEUTRE"; "PI_EI"; "PI_EP"; "PP_EI"; "PP_EP"], ...
    [107.5; 107.5; 107.5; 107.5; 107.5], ...
    [130;   133.5;   133.5;   133.5;   133.5], ...
    'VariableNames', {'FolderName', 'ConditionLabel', 'StartTime', 'EndTime'} ...
);

%% === ROI À ANALYSER ===
% Ici, on garde la même logique que ton ancien script :
% colonne 3 = Centre
% colonne 4 = Tete
% colonne 5 = Seins
% colonne 6 = Genital

roiCols = [3 4 5 6];
roiNames = ["Centre", "Tete", "Seins", "Genital"];

%% === INITIALISATION ===

finalSummary = table();
errorLog = {};

%% === BOUCLE SUR LES CONDITIONS ===

for c = 1:height(conditionsInfo)

    folderName = conditionsInfo.FolderName(c);
    conditionLabel = conditionsInfo.ConditionLabel(c);
    startTime = conditionsInfo.StartTime(c);
    endTime = conditionsInfo.EndTime(c);

    conditionFolder = fullfile(baseFolder, folderName);

    if ~exist(conditionFolder, 'dir')
        warning('Dossier absent : %s', conditionFolder);
        errorLog(end+1,:) = {string("ALL"), string(conditionLabel), ...
            sprintf('Dossier absent : %s', conditionFolder)};
        continue;
    end

    fprintf('\n=== Condition : %s | Dossier : %s ===\n', conditionLabel, folderName);

    %% Trouver les fichiers GRAD dans le sous-dossier
    filesCSV = dir(fullfile(conditionFolder, 'GRAD_*.csv'));
    filesXLSX = dir(fullfile(conditionFolder, 'GRAD_*.xlsx'));
    fileList = [filesCSV; filesXLSX];

    if isempty(fileList)
        warning('Aucun fichier GRAD trouvé dans : %s', conditionFolder);
        errorLog(end+1,:) = {string("ALL"), string(conditionLabel), ...
            sprintf('Aucun fichier GRAD trouvé dans : %s', conditionFolder)};
        continue;
    end

    %% === BOUCLE SUR LES FICHIERS PARTICIPANTS ===

    for f = 1:numel(fileList)

        fileName = fileList(f).name;
        filePath = fullfile(fileList(f).folder, fileName);

        fprintf('Traitement : %s\n', fileName);

        try
            %% === EXTRAIRE LE PARTICIPANT À PARTIR DU NOM DE FICHIER ===

            participantMatch = regexp(fileName, 'ETS-PS\d+', 'match');

            if isempty(participantMatch)
                error('Impossible de détecter le participant dans le nom du fichier.');
            end

            Participant = string(participantMatch{1});

            %% === LIRE LE FICHIER ===

            GRAD = readtable(filePath);

            if isempty(GRAD)
                error('Fichier vide.');
            end

            %% === VÉRIFIER LA COLONNE TIME ===

            if ~ismember('Time', GRAD.Properties.VariableNames)
                error('Colonne Time absente.');
            end

            %% === RETIRER LES LIGNES INVALIDES ===
            % On retire les lignes où AngleYeuxDevant == -1, si la colonne existe.

            if ismember('AngleYeuxDevant', GRAD.Properties.VariableNames)
                rowsInvalid = (GRAD.AngleYeuxDevant == -1);
                GRAD(rowsInvalid,:) = [];
            end

            if isempty(GRAD)
                error('Données vides après retrait des lignes invalides.');
            end

            %% === RECALER LE TEMPS ===

            GRAD.Time = GRAD.Time - GRAD.Time(1);

            %% === EXTRAIRE LE SEGMENT TEMPOREL ===

            GRADseg = GRAD(GRAD.Time >= startTime & GRAD.Time <= endTime, :);

            if isempty(GRADseg)
                error('Segment vide entre %.2f et %.2f secondes.', startTime, endTime);
            end

            %% === VÉRIFIER QUE LES COLONNES ROI EXISTENT ===

            if width(GRADseg) < max(roiCols)
                error('Le fichier contient seulement %d colonnes, mais les colonnes ROI 3 à 6 sont attendues.', width(GRADseg));
            end

            %% === CRÉER LA LIGNE DE RÉSULTATS ===

            row = struct();
            row.Participant = Participant;
            row.Condition = string(conditionLabel);
            row.StartTime = startTime;
            row.EndTime = endTime;
            row.SegDuration = endTime - startTime;
            row.NPoints = height(GRADseg);

            %% === CALCUL DES MÉTRIQUES PAR ROI ===

            for r = 1:numel(roiCols)

                roiCol = roiCols(r);
                roiName = roiNames(r);

                x = GRADseg{:, roiCol};
                x = double(x(:));

                % Nettoyage de sécurité
                x = x(~isnan(x) & ~isinf(x));

                if isempty(x)
                    meanVal = NaN;
                    sdVal = NaN;
                    cvVal = NaN;
                    d2Val = NaN;
                else
                    meanVal = mean(x, 'omitnan');
                    sdVal = std(x, 'omitnan');

                    if abs(meanVal) < eps
                        cvVal = NaN;
                    else
                        cvVal = sdVal / meanVal;
                    end

                    % D2 / correlation dimension
                    try
                        d2Val = correlationDimension(x);
                    catch ME_D2
                        warning('D2 impossible pour %s - %s - %s : %s', ...
                            Participant, conditionLabel, roiName, ME_D2.message);
                        d2Val = NaN;
                    end
                end

                row.("Mean" + roiName) = meanVal;
                row.("SD" + roiName) = sdVal;
                row.("CV" + roiName) = cvVal;
                row.("CorDim" + roiName) = d2Val;

            end

            %% === AJOUTER AU TABLEAU FINAL ===

            rowTable = struct2table(row);

            if isempty(finalSummary)
                finalSummary = rowTable;
            else
                finalSummary = [finalSummary; rowTable];
            end

        catch ME

            warning('Erreur pour %s | %s : %s', fileName, conditionLabel, ME.message);

            participantForLog = "UNKNOWN";
            participantMatch = regexp(fileName, 'ETS-PS\d+', 'match');
            if ~isempty(participantMatch)
                participantForLog = string(participantMatch{1});
            end

            errorLog(end+1,:) = {participantForLog, string(conditionLabel), string(ME.message)};

            continue;

        end

    end
end

%% === TRIER LES RÉSULTATS ===

if ~isempty(finalSummary)
    try
        finalSummary = sortrows(finalSummary, {'Participant', 'Condition'});
    catch
        warning('Tri impossible.');
    end
end

%% === EXPORT EXCEL ===

if ~isempty(finalSummary)
    writetable(finalSummary, outputPath, 'Sheet', 'Resume');
    fprintf('\nRésumé exporté : %s\n', outputPath);
else
    warning('finalSummary est vide. Aucune donnée à écrire.');
end

if ~isempty(errorLog)
    errorTable = cell2table(errorLog, ...
        'VariableNames', {'Participant', 'Condition', 'ErrorMessage'});
    writetable(errorTable, outputPath, 'Sheet', 'Erreurs');
end

toc;